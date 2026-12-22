Attribute VB_Name = "mod_Workload_Heatmap"
' @Title: 每位測試員工作量熱圖
' @Covers: n300_vba_015
' @Summary: 按日期同測試員計算估計時數，用顏色標示閒置、適中同超額。
' @Category: closing
' @App: Excel
' @Macro: Draw_Workload
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Spreads Est Hours of every case that is not finished evenly over its
' working days (Planned Start to Planned End, Monday to Friday), and
' shows hours per tester per day on a new sheet.
' Blue = light, green = fine, red = too much. Cases without a tester,
' dates or hours are counted in the message.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const LOW_HOURS As Long = 3 ' under this: light
Private Const HIGH_HOURS As Long = 7 ' over this: too much

Private Const MOD_NAME As String = "mod_Workload_Heatmap"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Draw_Workload()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Draw_Workload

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

Private Sub Run_Draw_Workload()
    Dim ws As Worksheet, o As Worksheet, r As Long, d As Long, n As Long, skip As Long, days As Long, who As String, h As Double, a As Double, b As Double, d1 As Double, d2 As Double, sum_ As Object, ppl As Object, k As Variant, over As Long, x As Double
    Dim cT As Long, cS As Long, cE As Long, cH As Long, cX As Long
    Set ws = Sh(SHEET_CASES)
    cT = Col(ws, "Tester")
    cS = Col(ws, "Planned Start")
    cE = Col(ws, "Planned End")
    cH = Col(ws, "Est Hours")
    cX = Col(ws, "Status", False)
    Set sum_ = Dict()
    Set ppl = Dict()
    d1 = 1E+99
    For r = 2 To LastRow(ws)
        If Verdict(Cel(ws, r, cX)) <> "Pass" Then
            who = Txt(ws.Cells(r, cT).Value)
            h = Num(ws.Cells(r, cH).Value)
            days = 0
            If Len(who) > 0 And h > 0 And IsDate(ws.Cells(r, cS).Value) And IsDate(ws.Cells(r, cE).Value) Then
                a = Int(ws.Cells(r, cS).Value2)
                b = Int(ws.Cells(r, cE).Value2)
                If b - a < 366 Then
                    For d = a To b
                        If Weekday(d, vbMonday) < 6 Then days = days + 1
                    Next d
                End If
            End If
            If days = 0 Then
                skip = skip + 1
            Else
                If Not ppl.Exists(who) Then ppl(who) = ppl.Count + 2
                For d = a To b
                    If Weekday(d, vbMonday) < 6 Then sum_(ppl(who) & "|" & d) = sum_(ppl(who) & "|" & d) + h / days
                Next d
                If a < d1 Then d1 = a
                If b > d2 Then d2 = b
            End If
        End If
    Next r
    If ppl.Count = 0 Then Fail "No unfinished case has a tester, dates and hours."
    Set o = NewSh("Workload")
    Head o, "Tester,Total"
    For Each k In ppl.Keys
        o.Cells(ppl(k), 1).Value = k
    Next k
    n = 2
    For d = d1 To d2
        If Weekday(d, vbMonday) < 6 Then
            n = n + 1
            o.Cells(1, n).Value = CDate(d)
            o.Cells(1, n).NumberFormat = "d/m"
            For r = 2 To ppl.Count + 1
                x = Round(sum_(r & "|" & d), 1)
                o.Cells(r, n).Value = x
                o.Cells(r, 2).Value = o.Cells(r, 2).Value + x
                If x > HIGH_HOURS Then
                    o.Cells(r, n).Interior.Color = 8420607
                    over = over + 1
                ElseIf x >= LOW_HOURS Then
                    o.Cells(r, n).Interior.Color = 13561798
                Else
                    o.Cells(r, n).Interior.Color = 16247773
                End If
            Next r
        End If
    Next d
    o.Columns.AutoFit
    Say ppl.Count & " tester(s). " & over & " day(s) over " & HIGH_HOURS & " hours. " & skip & " case(s) skipped (no tester, dates or hours)."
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

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function

Private Function Verdict(ByVal v As Variant) As String
    ' Pass / Fail / Blocked / Not Run, English or Chinese
    Dim s As String
    s = LCase$(Txt(v))
    Select Case s
        Case "pass", "passed", "ok", "p", ChrW(&H901A) & ChrW(&H904E): Verdict = "Pass"
        Case "fail", "failed", "f", ChrW(&H5931) & ChrW(&H6557): Verdict = "Fail"
        Case "blocked", "block", "b", ChrW(&H963B) & ChrW(&H585E): Verdict = "Blocked"
        Case Else: Verdict = "Not Run"
    End Select
End Function
