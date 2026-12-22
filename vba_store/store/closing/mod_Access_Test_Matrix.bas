Attribute VB_Name = "mod_Access_Test_Matrix"
' @Title: 權限測試結果矩陣填寫器
' @Covers: n300_vba_093
' @Summary: 喺角色對功能矩陣點選允許或拒絕，並同預期權限即時比較。
' @Category: closing
' @App: Excel
' @Macro: Make_Access_Test / Mark_Allowed / Mark_Refused / Access_Test_Summary
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Expected Access has functions down, roles across and Y or N in each
' box. Make_Access_Test makes an empty copy for testing. Select boxes
' there and run Mark_Allowed or Mark_Refused: green means as expected,
' red means different. Access_Test_Summary counts them.
'==============================================================

' ---- Settings ----
Private Const SHEET_EXP As String = "Expected Access"
Private Const SHEET_TEST As String = "Access Test"

Private Const MOD_NAME As String = "mod_Access_Test_Matrix"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Access_Test()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Access_Test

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

Private Sub Run_Make_Access_Test()
    Dim e As Worksheet, o As Worksheet
    Set e = Sh(SHEET_EXP)
    If HasSh(SHEET_TEST) Then Fail "Sheet """ & SHEET_TEST & """ already exists. Rename it before starting a new test."
    Set o = NewSh(SHEET_TEST)
    o.Range("A1").Resize(1, LastCol(e)).Value = e.Range("A1").Resize(1, LastCol(e)).Value
    o.Range("A1").Resize(LastRow(e), 1).Value = e.Range("A1").Resize(LastRow(e), 1).Value
    o.Range("A1").Resize(LastRow(e), LastCol(e)).Borders.Color = 12566463
    o.Rows(1).Font.Bold = True
    o.Columns.AutoFit
    Application.Goto o.Range("B2")
End Sub

Public Sub Mark_Allowed()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Mark_Allowed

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

Private Sub Run_Mark_Allowed()
    Mark "Y"
End Sub

Public Sub Mark_Refused()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Mark_Refused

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

Private Sub Run_Mark_Refused()
    Mark "N"
End Sub

Public Sub Access_Test_Summary()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Access_Test_Summary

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

Private Sub Run_Access_Test_Summary()
    Dim e As Worksheet, o As Worksheet, r As Long, c As Long, ok As Long, bad As Long, wait_ As Long, s As String
    Set e = Sh(SHEET_EXP)
    Set o = Sh(SHEET_TEST)
    For r = 2 To LastRow(e)
        For c = 2 To LastCol(e)
            If Len(Txt(o.Cells(r, c).Value)) = 0 Then
                wait_ = wait_ + 1
            ElseIf Txt(o.Cells(r, c).Value) = Plan(e, r, c) Then
                ok = ok + 1
            Else
                bad = bad + 1
                If bad <= 15 Then s = s & vbCrLf & "  " & o.Cells(1, c).Value & " / " & o.Cells(r, 1).Value & ": " & IIf(Plan(e, r, c) = "N", "should be refused but was ALLOWED", "should be allowed but was refused")
            End If
        Next c
    Next r
    Say "As expected: " & ok & vbCrLf & "Different: " & bad & vbCrLf & "Not tested: " & wait_ & s
End Sub

Private Sub Mark(ByVal v As String)
    Dim e As Worksheet, o As Worksheet, c As Range, rg As Range
    Set e = Sh(SHEET_EXP)
    Set o = Sh(SHEET_TEST)
    If Not ActiveSheet Is o Or TypeName(Selection) <> "Range" Then Fail "Select boxes on sheet """ & SHEET_TEST & """ first."
    Set rg = Intersect(Selection, o.Range("B2").Resize(LastRow(e) - 1, LastCol(e) - 1))
    If rg Is Nothing Then Fail "Select boxes inside the matrix."
    For Each c In rg.Cells
        c.Value = v
        c.HorizontalAlignment = xlCenter
        c.Interior.Color = IIf(Plan(e, c.Row, c.Column) = v, 13561798, 8420607)
    Next c
End Sub

Private Function Plan(ByVal e As Worksheet, ByVal r As Long, ByVal c As Long) As String
    ' A blank box in Expected Access counts as not allowed
    Plan = IIf(UCase$(Left$(Txt(e.Cells(r, c).Value), 1)) = "Y", "Y", "N")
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
