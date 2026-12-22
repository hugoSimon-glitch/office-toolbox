Attribute VB_Name = "mod_Approval_Ladder"
' @Title: 審批額度階梯圖產生
' @Covers: n300_vba_096
' @Summary: 由審批額度表畫出各級人員金額範圍，標示重疊同空隙。
' @Category: closing
' @App: Excel
' @Macro: Draw_Approval_Ladder
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs Approval Limits: Level, From, To (blank To = no upper limit).
' Draws the ranges as a bar chart and lists overlaps and gaps between
' levels. Two neighbouring levels should meet, such as 0 - 10,000 and
' 10,000.01 - 50,000.
'==============================================================

' ---- Settings ----
Private Const SHEET_LIM As String = "Approval Limits"
Private Const UNIT As Double = 0.01

Private Const MOD_NAME As String = "mod_Approval_Ladder"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Draw_Approval_Ladder()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Draw_Approval_Ladder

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

Private Sub Run_Draw_Approval_Ladder()
    Dim ws As Worksheet, o As Worksheet, n As Long, r As Long, i As Long, j As Long, a() As Variant, t As Variant, hi As Double, bad As Long, co As Object, s As String, top As Double
    Set ws = Sh(SHEET_LIM)
    ReDim a(1 To LastRow(ws), 1 To 3)
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Level")).Value)) > 0 Then
            n = n + 1
            a(n, 1) = Txt(ws.Cells(r, Col(ws, "Level")).Value)
            a(n, 2) = Num(ws.Cells(r, Col(ws, "From")).Value)
            a(n, 3) = IIf(Len(Txt(ws.Cells(r, Col(ws, "To")).Value)) = 0, 1E+15, Num(ws.Cells(r, Col(ws, "To")).Value))
            If a(n, 3) < a(n, 2) Then Fail a(n, 1) & ": To is smaller than From."
            If a(n, 3) < 1E+15 Then top = WorksheetFunction.Max(top, a(n, 3))
            top = WorksheetFunction.Max(top, a(n, 2))
        End If
    Next r
    If n = 0 Then Fail "There are no levels."
    For i = 1 To n - 1
        For j = i + 1 To n
            If a(j, 2) < a(i, 2) Then
                For r = 1 To 3
                    t = a(i, r)
                    a(i, r) = a(j, r)
                    a(j, r) = t
                Next r
            End If
        Next j
    Next i
    Set o = NewSh("Approval Ladder")
    Head o, "Level,From,Width,To,Check"
    hi = -1
    For i = 1 To n
        s = "OK"
        If i = 1 And a(i, 2) > UNIT Then s = "Nobody covers 0 to " & Format$(a(i, 2), "#,##0.00")
        If i > 1 Then
            If a(i, 2) <= hi - UNIT / 2 + 0.000001 And a(i, 2) < hi Then
                s = "Overlaps the level before (up to " & Format$(hi, "#,##0.00") & ")"
            ElseIf a(i, 2) > hi + UNIT * 1.5 Then
                s = "Gap: " & Format$(hi, "#,##0.00") & " to " & Format$(a(i, 2), "#,##0.00")
            End If
        End If
        PutRow o, i + 1, a(i, 1), a(i, 2), IIf(a(i, 3) = 1E+15, top * 1.2, a(i, 3)) - a(i, 2), IIf(a(i, 3) = 1E+15, "No limit", a(i, 3)), s
        If s <> "OK" Then
            bad = bad + 1
            o.Cells(i + 1, 5).Interior.Color = 13551615
        End If
        If a(i, 3) > hi Then hi = a(i, 3)
    Next i
    If hi < 1E+15 Then o.Cells(n + 3, 1).Value = "Nobody can approve more than " & Format$(hi, "#,##0.00")
    o.Range("B:D").NumberFormat = "#,##0.00"
    o.Columns.AutoFit
    Set co = o.Shapes.AddChart2(297, xlBarStacked, 10, (n + 5) * 16, 620, 60 + n * 34)
    co.Chart.SetSourceData o.Range("A1:C" & n + 1)
    co.Chart.FullSeriesCollection(1).Format.Fill.Visible = msoFalse
    co.Chart.HasTitle = True
    co.Chart.ChartTitle.Text = "Approval range by level"
    co.Chart.HasLegend = False
    Say n & " level(s), " & bad & " overlap(s) or gap(s)."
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
