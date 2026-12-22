Attribute VB_Name = "mod_Attendance_Hours"
' @Title: UAT 參與部門出席與投入時數表
' @Covers: n300_vba_119
' @Summary: 按日登記各部門測試員出席同投入時數，對比計劃時數並標示人手不足部門。
' @Category: closing
' @App: Excel
' @Macro: Summarise_Attendance
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Log daily hours on Attendance (Date, Department, Tester, Hours) and
' plan on Planned Hours (Department, Planned Hours). The summary shows
' people, days, actual against planned hours, and marks departments
' below SHORT_PCT percent of plan. Missing sheets are created.
'==============================================================

' ---- Settings ----
Private Const SHEET_ATT As String = "Attendance"
Private Const SHEET_PLAN As String = "Planned Hours"
Private Const SHORT_PCT As Long = 80

Private Const MOD_NAME As String = "mod_Attendance_Hours"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Summarise_Attendance()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Summarise_Attendance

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

Private Sub Run_Summarise_Attendance()
    Dim ws As Worksheet, pl As Worksheet, o As Worksheet, h As Object, pp As Object, dy As Object, p As Object, r As Long, d As String, k As Variant, n As Long, a As Double, b As Double, short As Long, bad As Long, x As Variant
    Set ws = GetSh(SHEET_ATT, "Date,Department,Tester,Hours")
    Set pl = GetSh(SHEET_PLAN, "Department,Planned Hours")
    If LastRow(ws) < 2 Then Fail "Fill in the " & SHEET_ATT & " and " & SHEET_PLAN & " sheets, then run again."
    Set h = Dict()
    Set pp = Dict()
    Set dy = Dict()
    Set p = Dict()
    For r = 2 To LastRow(pl)
        d = Txt(pl.Cells(r, Col(pl, "Department")).Value)
        If Len(d) > 0 Then
            p(d) = Num(p(d)) + Num(pl.Cells(r, Col(pl, "Planned Hours")).Value)
            If Not h.Exists(d) Then h(d) = 0
        End If
    Next r
    For r = 2 To LastRow(ws)
        d = Txt(ws.Cells(r, Col(ws, "Department")).Value)
        If Len(d) > 0 Then
            x = Num(ws.Cells(r, Col(ws, "Hours")).Value)
            ws.Cells(r, Col(ws, "Hours")).Interior.Pattern = xlNone
            If x < 0 Or x > 24 Or Not IsDate(ws.Cells(r, Col(ws, "Date")).Value) Then
                ws.Cells(r, Col(ws, "Hours")).Interior.Color = 13551615
                bad = bad + 1
            Else
                h(d) = h(d) + x
                pp(d & "|" & Txt(ws.Cells(r, Col(ws, "Tester")).Value)) = 1
                dy(d & "|" & ws.Cells(r, Col(ws, "Date")).Value2) = 1
            End If
        End If
    Next r
    Set o = NewSh("Attendance Summary")
    Head o, "Department,Testers,Days,Actual Hours,Planned Hours,Achieved %,Result"
    n = 1
    For Each k In h.Keys
        n = n + 1
        a = h(k)
        b = Num(p(k))
        PutRow o, n, k, Hits(pp, k), Hits(dy, k), a, b, Empty, ""
        If b = 0 Then
            o.Cells(n, 7).Value = "No plan"
            o.Cells(n, 7).Interior.Color = 10284031
        Else
            o.Cells(n, 6).Value = a / b
            o.Cells(n, 7).Value = IIf(a / b * 100 < SHORT_PCT, "Short of people", "OK")
            o.Cells(n, 7).Interior.Color = IIf(a / b * 100 < SHORT_PCT, 13551615, 13561798)
            If a / b * 100 < SHORT_PCT Then short = short + 1
        End If
    Next k
    o.Columns(6).NumberFormat = "0%"
    o.Columns.AutoFit
    Say h.Count & " department(s), " & short & " below " & SHORT_PCT & "% of plan." & IIf(bad > 0, vbCrLf & bad & " line(s) with a wrong date or hours were left out (red).", "")
End Sub

Private Function Hits(ByVal d As Object, ByVal k As String) As Long
    Dim x As Variant
    For Each x In d.Keys
        If StrComp(Left$(x, Len(k) + 1), k & "|", vbTextCompare) = 0 Then Hits = Hits + 1
    Next x
End Function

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
