Attribute VB_Name = "mod_Data_Snapshot"
' @Title: 測試資料版本快照與還原
' @Covers: n300_vba_026
' @Summary: 為測試資料表建立帶時間嘅快照，可列出版本並還原到新工作表比較。
' @Category: files
' @App: Excel
' @Macro: Save_Snapshot / Restore_Snapshot
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Save_Snapshot keeps a values-only copy of the active sheet as a hidden
' sheet and lists it on the Snapshots sheet. Restore_Snapshot asks for
' the snapshot number and puts it on a NEW sheet, so your current data
' is never overwritten.
'==============================================================

' ---- Settings ----
Private Const SHEET_LIST As String = "Snapshots"

Private Const MOD_NAME As String = "mod_Data_Snapshot"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Save_Snapshot()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Save_Snapshot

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

Private Sub Run_Save_Snapshot()
    Dim src As Worksheet, ws As Worksheet, ls As Worksheet, r As Long, nm As String, why As String
    Set src = ActiveSheet
    why = Ask("Short note for this snapshot:", "Before test")
    Set ls = GetSh(SHEET_LIST, "No.,Sheet,Snapshot,Taken On,Rows,Note")
    r = LastRow(ls) + 1
    nm = "SNAP" & Format$(r - 1, "000") & " " & Format$(Now, "mmdd hhnn")
    src.Copy After:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count)
    Set ws = ActiveSheet
    ws.Name = nm
    If ws.ProtectContents Then ws.Unprotect
    ws.UsedRange.Value = ws.UsedRange.Value
    PutRow ls, r, r - 1, src.Name, nm, Now, LastRow(src) - 1, why
    ls.Columns(4).NumberFormat = "yyyy-mm-dd hh:mm"
    ls.Columns.AutoFit
    Application.Goto src.Range("A1")
    ws.Visible = xlSheetHidden
    Say "Snapshot " & r - 1 & " of """ & src.Name & """ saved."
End Sub

Public Sub Restore_Snapshot()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Restore_Snapshot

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

Private Sub Run_Restore_Snapshot()
    Dim ls As Worksheet, ws As Worksheet, s As String, r As Long
    Set ls = Sh(SHEET_LIST)
    s = Ask("Snapshot number to restore:", CStr(LastRow(ls) - 1))
    For r = 2 To LastRow(ls)
        If Txt(ls.Cells(r, 1).Value) = s Then Exit For
    Next r
    If r > LastRow(ls) Then Fail "Snapshot " & s & " is not in the list."
    Set ws = Sh(Txt(ls.Cells(r, 3).Value))
    ws.Visible = xlSheetVisible
    ws.Copy After:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count)
    ActiveSheet.Name = "Restored " & s & " " & Format$(Now, "hhnnss")
    s = ActiveSheet.Name
    ws.Visible = xlSheetHidden
    Say "Restored to the new sheet """ & s & """. The original sheet is unchanged."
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
