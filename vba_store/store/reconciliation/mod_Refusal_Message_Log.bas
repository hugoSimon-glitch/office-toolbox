Attribute VB_Name = "mod_Refusal_Message_Log"
' @Title: 權限拒絕訊息驗證記錄表
' @Covers: n300_vba_105
' @Summary: 記錄負面權限測試時系統實際顯示嘅訊息，對照預期訊息，標示冇攔截或者訊息唔清楚嘅功能。
' @Category: reconciliation
' @App: Excel
' @Macro: Log_Refusal_Test / Check_Refusal_Messages
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' For tests where the system should refuse. Log_Refusal_Test records
' role, function, expected message and what was really shown.
' Check_Refusal_Messages marks: Not blocked (blank or "none"), Unclear
' (a technical message or very short), Different wording, or OK.
'==============================================================

' ---- Settings ----
Private Const SHEET_LOG As String = "Refusal Tests"
Private Const TECH_WORDS As String = "exception,null,stack,undefined,sql,ora-,http 5,500,error code,unknown error"

Private Const MOD_NAME As String = "mod_Refusal_Message_Log"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Log_Refusal_Test()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Log_Refusal_Test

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

Private Sub Run_Log_Refusal_Test()
    Dim ws As Worksheet, r As Long, a As String, b As String, c As String, d As String
    a = Ask("Role or user tested:")
    b = Ask("Function tried:")
    If Len(a) = 0 Or Len(b) = 0 Then Fail "Role and function are needed."
    c = Ask("Expected message:")
    d = Ask("Message really shown (type none if it was not blocked):")
    Set ws = GetSh(SHEET_LOG, "Tested On,Tester,Role,Function,Expected Message,Actual Message,Result")
    r = LastRow(ws) + 1
    PutRow ws, r, Now, Application.UserName, a, b, c, d
    ws.Columns(1).NumberFormat = "yyyy-mm-dd hh:mm"
    Judge ws, r
    Say b & ": " & ws.Cells(r, 7).Value
End Sub

Public Sub Check_Refusal_Messages()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Refusal_Messages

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

Private Sub Run_Check_Refusal_Messages()
    Dim ws As Worksheet, r As Long, n As Long, x As Long
    Set ws = Sh(SHEET_LOG)
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Function")).Value)) > 0 Then
            Judge ws, r
            n = n + 1
            If Left$(ws.Cells(r, Col(ws, "Result")).Value, 3) = "NOT" Then x = x + 1
        End If
    Next r
    Look ws
    Say n & " refusal test(s), " & x & " NOT blocked by the system, " & n - x - WorksheetFunction.CountIf(ws.Columns(Col(ws, "Result")), "OK") & " with an unclear or different message."
End Sub

Private Sub Judge(ByVal ws As Worksheet, ByVal r As Long)
    Dim e As String, a As String, s As String, w_ As Variant
    e = LCase$(Txt(ws.Cells(r, Col(ws, "Expected Message")).Value))
    a = LCase$(Txt(ws.Cells(r, Col(ws, "Actual Message")).Value))
    s = "OK"
    If Len(a) = 0 Or a = "none" Or a = "no message" Or a = "allowed" Then
        s = "NOT BLOCKED"
    ElseIf Len(e) > 0 And InStr(a, e) > 0 Then
        s = "OK"
    Else
        If Len(e) > 0 Then s = "Different wording"
        If Len(a) < 8 Then s = "Unclear message"
        For Each w_ In Split(TECH_WORDS, ",")
            If InStr(a, w_) > 0 Then s = "Unclear message (technical)"
        Next w_
    End If
    ws.Cells(r, Col(ws, "Result")).Value = s
    ws.Cells(r, Col(ws, "Result")).Interior.Color = IIf(s = "OK", 13561798, IIf(s = "NOT BLOCKED", 8420607, 10284031))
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
