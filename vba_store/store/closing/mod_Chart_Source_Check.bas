Attribute VB_Name = "mod_Chart_Source_Check"
' @Title: 圖表數值與來源範圍檢查
' @Covers: n300_vba_089
' @Summary: 列出活頁簿圖表名稱、系列範圍、最後更新值同指向空白或錯誤範圍項目。
' @Category: closing
' @App: Excel
' @Macro: Check_Chart_Sources
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Lists every chart in the workbook with each series: where its values
' come from, how many points, the last value, and problems such as a
' broken link (#REF!), an empty range, error values, a link to another
' file, or a table that has grown past the chart's range.
'==============================================================

Private Const MOD_NAME As String = "mod_Chart_Source_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Chart_Sources()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Chart_Sources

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

Private Sub Run_Check_Chart_Sources()
    Dim ws As Worksheet, co As Object, ch As Object, o As Worksheet, n As Long, k As Long, bad As Long, start_ As Worksheet
    Set start_ = ActiveSheet
    Set o = NewSh("Chart Check")
    Head o, "Sheet,Chart,Series,Values From,Points,Last Value,Problem"
    k = 1
    For Each ws In ActiveWorkbook.Worksheets
        If Not ws Is o Then
            For Each co In ws.ChartObjects
                n = n + 1
                OneChart o, k, bad, ws.Name, co.Name, co.Chart
            Next co
        End If
    Next ws
    For Each ch In ActiveWorkbook.Charts
        n = n + 1
        OneChart o, k, bad, ch.Name, "(chart sheet)", ch
    Next ch
    If n = 0 Then
        Application.DisplayAlerts = False
        o.Delete
        Fail "There is no chart in this workbook."
    End If
    Look o
    Say n & " chart(s), " & bad & " series with a problem."
End Sub

Private Sub OneChart(ByVal o As Worksheet, ByRef k As Long, ByRef bad As Long, ByVal shName As String, ByVal nm As String, ByVal ch As Object)
    Dim s As Object, f As String, p As Variant, rg As Range, c As Range, why As String, last As Variant, cnt As Long, er As Long, blank_ As Long, nm2 As String
    For Each s In ch.FullSeriesCollection
        f = ""
        why = ""
        last = Empty
        cnt = 0
        er = 0
        blank_ = 0
        nm2 = ""
        Set rg = Nothing
        On Error Resume Next
        f = s.Formula
        nm2 = s.Name
        p = Split(Mid$(f, InStr(f, "(") + 1), ",")
        f = p(2)
        Set rg = Application.Range(f)
        On Error GoTo 0
        If InStr(f, "#REF!") > 0 Then
            why = "Broken link (#REF!)"
        ElseIf InStr(f, "[") > 0 Then
            why = "Linked to another file"
        ElseIf rg Is Nothing Then
            why = "Not linked to cells"
        Else
            For Each c In rg.Cells
                cnt = cnt + 1
                If IsError(c.Value) Then
                    er = er + 1
                ElseIf IsEmpty(c.Value) Then
                    blank_ = blank_ + 1
                Else
                    last = c.Value
                End If
            Next c
            If er > 0 Then why = er & " error value(s)"
            If blank_ = cnt Then
                why = "Range is empty"
            ElseIf blank_ > 0 Then
                why = why & IIf(Len(why) > 0, "; ", "") & blank_ & " blank point(s)"
            End If
            If rg.Areas.Count = 1 And rg.Columns.Count = 1 And cnt > 1 And blank_ = 0 Then
                If Not IsEmpty(rg.Cells(cnt, 1).Offset(1, 0).Value) And IsNumeric(rg.Cells(cnt, 1).Offset(1, 0).Value) Then why = why & IIf(Len(why) > 0, "; ", "") & "More data below the range"
            End If
        End If
        k = k + 1
        PutRow o, k, shName, nm, nm2, f, cnt, last, IIf(Len(why) > 0, why, "OK")
        If Len(why) > 0 Then
            bad = bad + 1
            o.Cells(k, 7).Interior.Color = 13551615
        End If
    Next s
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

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

Private Sub Look(ByVal ws As Worksheet)
    ' Column widths, wrapping and a filter on row 1
    Dim c As Long, n As Long
    n = LastCol(ws)
    ws.Range(ws.Columns(1), ws.Columns(n)).AutoFit
    For c = 1 To n
        If ws.Columns(c).ColumnWidth > 50 Then
            ws.Columns(c).ColumnWidth = 50
            ws.Columns(c).WrapText = True
        End If
    Next c
    If Not ws.AutoFilterMode And LastRow(ws) > 1 Then ws.Cells(1, 1).Resize(LastRow(ws), n).AutoFilter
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
