Attribute VB_Name = "mod_Rollback_Clock"
' @Title: 上線回退決定時間提示板
' @Covers: n300_vba_115
' @Summary: 按目前進度同剩餘回退時間顯示剩餘時間、必須決定時間同未完成步驟。
' @Category: closing
' @App: Excel
' @Macro: Show_Rollback_Clock
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Shows the latest moment to decide on a rollback. Type when the old
' service must be back, how long a rollback takes and a safety margin.
' Times are formulas: press F9 to refresh. Unfinished Runbook tasks that
' would end after the decision time are listed.
'==============================================================

' ---- Settings ----
Private Const SHEET_RB As String = "Rollback Clock"
Private Const SHEET_RUN As String = "Runbook"

Private Const MOD_NAME As String = "mod_Rollback_Clock"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Show_Rollback_Clock()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Rollback_Clock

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

Private Sub Run_Show_Rollback_Clock()
    Dim o As Worksheet, rn As Worksheet, r As Long, k As Long, d As Double, n As Long, late As Long
    If Not HasSh(SHEET_RB) Then
        Set o = NewSh(SHEET_RB)
        o.Range("A1").Value = "Rollback decision"
        o.Range("A1").Font.Size = 16
        o.Range("A3:A5").Value = Application.Transpose(Array("Old service must be back by", "Minutes needed to roll back", "Safety margin (minutes)"))
        o.Range("B3").Value = CDate(Date + 1 + 0.375)
        o.Range("B4").Value = 120
        o.Range("B5").Value = 30
        o.Range("B3:B5").Interior.Color = 13431551
        o.Range("A7:A9").Value = Application.Transpose(Array("DECIDE BY", "Time left", "Now"))
        o.Range("B7").Formula = "=B3-(B4+B5)/1440"
        o.Range("B8").Formula = "=IF(NOW()>B7,""PASSED"",TEXT(B7-NOW(),""[h]:mm""))"
        o.Range("B9").Formula = "=NOW()"
        o.Range("B3,B7,B9").NumberFormat = "yyyy-mm-dd hh:mm"
        o.Range("A7:B8").Font.Size = 20
        o.Range("A7:B8").Font.Bold = True
        With o.Range("B8").FormatConditions.Add(xlExpression, , "=NOW()>$B$7")
            .Interior.Color = 8420607
        End With
        With o.Range("B8").FormatConditions.Add(xlExpression, , "=$B$7-NOW()<1/24")
            .Interior.Color = 10284031
        End With
        o.Columns(1).ColumnWidth = 40
        o.Range("B:E").ColumnWidth = 24
        o.Range("B:B").HorizontalAlignment = xlLeft
    End If
    Set o = Sh(SHEET_RB)
    If Not IsNumeric(o.Range("B3").Value2) Or Not IsNumeric(o.Range("B4").Value) Or Not IsNumeric(o.Range("B5").Value) Then Fail "Please check the three yellow cells."
    o.Calculate
    d = o.Range("B7").Value2
    o.Range("A12:E500").Clear
    If HasSh(SHEET_RUN) Then
        Set rn = Sh(SHEET_RUN)
        Head o, "Unfinished Task,Owner,Forecast End,State,After Decision Time?", 12
        k = 12
        For r = 2 To LastRow(rn)
            If Len(Txt(rn.Cells(r, Col(rn, "Task")).Value)) > 0 And Len(Txt(rn.Cells(r, Col(rn, "Finished")).Value)) = 0 Then
                k = k + 1
                PutRow o, k, rn.Cells(r, Col(rn, "Task")).Value, rn.Cells(r, Col(rn, "Owner")).Value, rn.Cells(r, Col(rn, "Forecast End")).Value, rn.Cells(r, Col(rn, "State")).Value
                If Num(rn.Cells(r, Col(rn, "Forecast End")).Value2) > d Then
                    o.Cells(k, 5).Value = "YES"
                    o.Cells(k, 1).Resize(1, 5).Interior.Color = 13551615
                    late = late + 1
                End If
            End If
        Next r
        n = k - 12
        o.Range("C13:C500").NumberFormat = "yyyy-mm-dd hh:mm"
    End If
    Application.Goto o.Range("A1")
    Say "Decide by " & Format$(d, "yyyy-mm-dd hh:nn") & " (time left: " & o.Range("B8").Value & ")." & vbCrLf & n & " unfinished task(s), " & late & " would end after that."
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
