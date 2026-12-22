Attribute VB_Name = "mod_Migration_Control"
' @Title: 遷移核對控制台工作表
' @Covers: n300_vba_061
' @Summary: 建立每張表來源列數、目標列數、總額、差額同簽核狀態，自動顯示紅黃綠。
' @Category: reconciliation
' @App: Excel
' @Macro: Make_Migration_Control / Refresh_Migration_Control
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Make_Migration_Control creates the control sheet. Fill in one line per
' table: Source Sheet, Target Sheet and Amount Column. Then
' Refresh_Migration_Control counts rows and totals from those sheets and
' shows green (equal), amber (equal but not signed) or red (different).
'==============================================================

' ---- Settings ----
Private Const SHEET_CTRL As String = "Migration Control"
Private Const TOLERANCE As Double = 0.01

Private Const MOD_NAME As String = "mod_Migration_Control"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Migration_Control()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Migration_Control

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

Private Sub Run_Make_Migration_Control()
    Dim ws As Worksheet
    If HasSh(SHEET_CTRL) Then Fail "The sheet already exists. Run Refresh_Migration_Control."
    Set ws = NewSh(SHEET_CTRL)
    Head ws, "Table,Source Sheet,Target Sheet,Amount Column,Source Rows,Target Rows,Row Difference,Source Total,Target Total,Total Difference,Light,Signed By,Signed On"
    ws.Columns.ColumnWidth = 15
    Freeze ws, 1, 1
    Say "Fill in columns A to D, then run Refresh_Migration_Control."
End Sub

Public Sub Refresh_Migration_Control()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Refresh_Migration_Control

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

Private Sub Run_Refresh_Migration_Control()
    Dim ws As Worksheet, r As Long, s As Worksheet, t As Worksheet, a As String, g_ As Long, y As Long, x As Long, same_ As Boolean
    Set ws = Sh(SHEET_CTRL)
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, 1).Value)) > 0 Then
            Set s = Sh(Txt(ws.Cells(r, 2).Value))
            Set t = Sh(Txt(ws.Cells(r, 3).Value))
            a = Txt(ws.Cells(r, 4).Value)
            ws.Cells(r, 5).Value = RowsOf(s)
            ws.Cells(r, 6).Value = RowsOf(t)
            ws.Cells(r, 7).Formula = "=F" & r & "-E" & r
            If Len(a) > 0 Then
                ws.Cells(r, 8).Value = SumOf(s, a)
                ws.Cells(r, 9).Value = SumOf(t, a)
            End If
            ws.Cells(r, 10).Formula = "=ROUND(I" & r & "-H" & r & ",2)"
            same_ = ws.Cells(r, 5).Value = ws.Cells(r, 6).Value And Abs(Num(ws.Cells(r, 9).Value) - Num(ws.Cells(r, 8).Value)) <= TOLERANCE
            If Not same_ Then
                ws.Cells(r, 11).Value = "RED"
                ws.Cells(r, 11).Interior.Color = 8420607
                x = x + 1
            ElseIf Len(Txt(ws.Cells(r, 12).Value)) = 0 Then
                ws.Cells(r, 11).Value = "AMBER"
                ws.Cells(r, 11).Interior.Color = 10284031
                y = y + 1
            Else
                ws.Cells(r, 11).Value = "GREEN"
                ws.Cells(r, 11).Interior.Color = 13561798
                g_ = g_ + 1
            End If
        End If
    Next r
    ws.Range("H:J").NumberFormat = "#,##0.00"
    Say "Green " & g_ & ", amber (not signed) " & y & ", red " & x & "." & vbCrLf & "Equal totals do not prove every record is right; use mod_Master_Compare for details."
End Sub

Private Function RowsOf(ByVal ws As Worksheet) As Long
    Dim r As Long
    For r = 2 To LastRow(ws)
        If WorksheetFunction.CountA(ws.Rows(r)) > 0 Then RowsOf = RowsOf + 1
    Next r
End Function

Private Function SumOf(ByVal ws As Worksheet, ByVal h As String) As Double
    Dim r As Long, c As Long, t As Variant
    c = Col(ws, h)
    t = CDec(0)
    For r = 2 To LastRow(ws)
        t = t + CDec(Num(ws.Cells(r, c).Value))
    Next r
    SumOf = t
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
