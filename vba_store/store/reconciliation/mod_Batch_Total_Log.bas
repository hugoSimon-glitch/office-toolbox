Attribute VB_Name = "mod_Batch_Total_Log"
' @Title: 介面批次總數快速比對
' @Covers: n300_vba_088
' @Summary: 輸入來源同目標批次列數、總額，計算差額並保存每日核對紀錄。
' @Category: reconciliation
' @App: Excel
' @Macro: Add_Batch_Totals / Show_Batch_Problems
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Add_Batch_Totals asks for the interface name, batch and the row count
' and total of source and target, then keeps the result with date and
' user on the Interface Totals sheet. Show_Batch_Problems lists the ones
' that did not match in the last 7 days.
'==============================================================

' ---- Settings ----
Private Const SHEET_LOG As String = "Interface Totals"
Private Const TOLERANCE As Double = 0.01
Private Const DAYS_BACK As Long = 7

Private Const MOD_NAME As String = "mod_Batch_Total_Log"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Add_Batch_Totals()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Add_Batch_Totals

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

Private Sub Run_Add_Batch_Totals()
    Dim ws As Worksheet, r As Long, a As String, b As String, v(1 To 4) As Double, i As Long, s As String, ok As Boolean
    a = Ask("Interface name:")
    b = Ask("Batch number:")
    If Len(a) = 0 Or Len(b) = 0 Then Fail "Interface name and batch are needed."
    For i = 1 To 4
        s = Replace(Ask(Choose(i, "Source rows:", "Target rows:", "Source total:", "Target total:")), ",", "")
        If Not IsNumeric(s) Then Fail "Please type a number. Nothing was saved."
        v(i) = CDbl(s)
    Next i
    Set ws = GetSh(SHEET_LOG, "Checked On,Checked By,Interface,Batch,Source Rows,Target Rows,Row Difference,Source Total,Target Total,Total Difference,Result,Remarks")
    r = LastRow(ws) + 1
    ok = v(1) = v(2) And Abs(v(4) - v(3)) <= TOLERANCE
    PutRow ws, r, Now, Application.UserName, a, b, v(1), v(2), v(2) - v(1), v(3), v(4), Round(v(4) - v(3), 2), IIf(ok, "Match", "DIFFERENT")
    ws.Cells(r, 11).Interior.Color = IIf(ok, 13561798, 13551615)
    ws.Columns(1).NumberFormat = "yyyy-mm-dd hh:mm"
    ws.Range("H:J").NumberFormat = "#,##0.00"
    ws.Columns.AutoFit
    Say a & " " & b & ": " & IIf(ok, "Match", "DIFFERENT - rows " & v(2) - v(1) & ", total " & Format$(v(4) - v(3), "#,##0.00"))
End Sub

Public Sub Show_Batch_Problems()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Batch_Problems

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

Private Sub Run_Show_Batch_Problems()
    Dim ws As Worksheet, r As Long, s As String, n As Long
    Set ws = Sh(SHEET_LOG)
    For r = 2 To LastRow(ws)
        If ws.Cells(r, 11).Value = "DIFFERENT" And ws.Cells(r, 1).Value >= Date - DAYS_BACK Then
            n = n + 1
            If n <= 20 Then s = s & vbCrLf & Format$(ws.Cells(r, 1).Value, "mm-dd") & "  " & ws.Cells(r, 3).Value & " " & ws.Cells(r, 4).Value & ": " & Format$(ws.Cells(r, 10).Value, "#,##0.00") & "  " & Txt(ws.Cells(r, 12).Value)
        End If
    Next r
    Say n & " batch(es) did not match in the last " & DAYS_BACK & " days." & s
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

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function
