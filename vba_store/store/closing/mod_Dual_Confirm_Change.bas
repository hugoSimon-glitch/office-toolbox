Attribute VB_Name = "mod_Dual_Confirm_Change"
' @Title: 敏感操作雙人確認記錄
' @Covers: n300_vba_099
' @Summary: 改動已簽核結果前要求填第二確認人同理由，將兩人姓名、時間同改動內容記錄存檔。
' @Category: closing
' @App: Excel
' @Macro: Lock_Signed_Sheet / Change_Signed_Cell
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Lock_Signed_Sheet locks the active sheet after sign-off (no password).
' To change one cell later, select it and run Change_Signed_Cell: it
' asks for the new value, the reason and two different names, writes
' everything to the Signed Changes sheet and locks the sheet again.
' This records the process; it does not prove who typed the names.
'==============================================================

' ---- Settings ----
Private Const SHEET_LOG As String = "Signed Changes"

Private Const MOD_NAME As String = "mod_Dual_Confirm_Change"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Lock_Signed_Sheet()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Lock_Signed_Sheet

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

Private Sub Run_Lock_Signed_Sheet()
    ActiveSheet.Protect
    Say "Sheet """ & ActiveSheet.Name & """ is locked. Use Change_Signed_Cell for changes."
End Sub

Public Sub Change_Signed_Cell()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Change_Signed_Cell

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

Private Sub Run_Change_Signed_Cell()
    Dim ws As Worksheet, c As Range, nv As String, why As String, a As String, b As String, lg As Worksheet, r As Long, old As String
    Set ws = ActiveSheet
    Set c = ActiveCell
    If ws.Name = SHEET_LOG Then Fail "The log itself cannot be changed here."
    If c.HasFormula Then Fail "This cell is a formula. Change its inputs instead."
    If IsError(c.Value) Then old = c.Text Else old = CStr(c.Value)
    nv = Ask("New value for " & c.Address(0, 0) & " (now: " & old & "):")
    If nv = old Then Fail "The value is the same. Nothing was changed."
    why = Ask("Reason:")
    a = Ask("Changed by:", Application.UserName)
    b = Ask("Confirmed by (another person):")
    If Len(why) = 0 Or Len(a) = 0 Or Len(b) = 0 Then Fail "Reason and both names are needed. Nothing was changed."
    If StrComp(a, b, vbTextCompare) = 0 Then Fail "The second person must be someone else. Nothing was changed."
    Set lg = GetSh(SHEET_LOG, "Time,Sheet,Cell,Old,New,Reason,Changed By,Confirmed By,Windows User")
    If lg.ProtectContents Then lg.Unprotect
    r = LastRow(lg) + 1
    PutRow lg, r, Now, ws.Name, c.Address(0, 0), old, nv, why, a, b, Environ$("USERNAME")
    lg.Columns(1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    lg.Columns.AutoFit
    lg.Protect
    If ws.ProtectContents Then ws.Unprotect
    If IsNumeric(nv) And VarType(c.Value) <> vbString Then
        c.Value = CDbl(nv)
    ElseIf IsDate(nv) And VarType(c.Value) = vbDate Then
        c.Value = CDate(nv)
    Else
        c.Value = IIf(Len(nv) > 0 And InStr("=+-@", Left$(nv & " ", 1)) > 0, "'", "") & nv
    End If
    ws.Protect
    Application.Goto c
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
