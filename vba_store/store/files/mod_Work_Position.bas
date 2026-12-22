Attribute VB_Name = "mod_Work_Position"
' @Title: 活頁簿開啟時還原工作位置
' @Covers: n300_vba_121
' @Summary: 記低離開時工作表、篩選同所在格，下次可一撳返回，唔會自動改資料。
' @Category: files
' @App: Excel
' @Macro: Save_Work_Position / Return_To_Position / Forget_Work_Position
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Save_Work_Position remembers the sheet, cell and filter you are on.
' Return_To_Position takes you back next time. It is stored in your own
' Windows profile, not in the workbook, so no data is changed.
' To save on closing, paste into ThisWorkbook in the VBA editor:
'   Private Sub Workbook_BeforeClose(Cancel As Boolean)
'       Save_Work_Position
'   End Sub
'==============================================================

' ---- Settings ----
Private Const STORE As String = "OfficeToolbox"

Private Const MOD_NAME As String = "mod_Work_Position"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Save_Work_Position()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Save_Work_Position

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

Private Sub Run_Save_Work_Position()
    Dim ws As Worksheet, s As String, i As Long, f As Object, c As String
    If TypeName(ActiveSheet) <> "Worksheet" Then Fail "Go to a normal sheet first."
    If Len(ActiveWorkbook.Path) = 0 Then Fail "Save the workbook first."
    Set ws = ActiveSheet
    s = ws.Name & vbTab & ActiveCell.Address(0, 0)
    If ws.AutoFilterMode Then
        s = s & vbTab & ws.AutoFilter.Range.Address(0, 0)
        For i = 1 To ws.AutoFilter.Filters.Count
            Set f = ws.AutoFilter.Filters(i)
            If f.On Then
                If f.Operator < 8 Then
                    If IsArray(f.Criteria1) Then c = Join(f.Criteria1, Chr$(31)) Else c = f.Criteria1
                    s = s & vbTab & i & Chr$(30) & f.Operator & Chr$(30) & c & Chr$(30)
                    If f.Operator = 1 Or f.Operator = 2 Then s = s & f.Criteria2
                End If
            End If
        Next i
    End If
    SaveSetting STORE, "Positions", ActiveWorkbook.FullName, s
    Application.StatusBar = "Position saved: " & ws.Name & "!" & ActiveCell.Address(0, 0)
End Sub

Public Sub Return_To_Position()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Return_To_Position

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

Private Sub Run_Return_To_Position()
    Dim s As String, a As Variant, ws As Worksheet, i As Long, p As Variant, note As String
    s = GetSetting(STORE, "Positions", ActiveWorkbook.FullName, "")
    If Len(s) = 0 Then Fail "No position is saved for this workbook."
    a = Split(s, vbTab)
    If Not HasSh(a(0)) Then Fail "Sheet """ & a(0) & """ no longer exists."
    Set ws = Sh(a(0))
    If ws.Visible <> xlSheetVisible Then Fail "Sheet """ & a(0) & """ is hidden."
    If UBound(a) >= 2 And Not ws.ProtectContents Then
        If ws.AutoFilterMode Then
            If ws.FilterMode Then ws.ShowAllData
        End If
        For i = 3 To UBound(a)
            p = Split(a(i), Chr$(30))
            On Error Resume Next
            If CLng(p(1)) = 7 Then
                ws.Range(a(2)).AutoFilter CLng(p(0)), Split(p(2), Chr$(31)), 7
            ElseIf CLng(p(1)) = 0 Then
                ws.Range(a(2)).AutoFilter CLng(p(0)), p(2)
            ElseIf Len(p(3)) > 0 Then
                ws.Range(a(2)).AutoFilter CLng(p(0)), p(2), CLng(p(1)), p(3)
            Else
                ws.Range(a(2)).AutoFilter CLng(p(0)), p(2), CLng(p(1))
            End If
            If Err.Number <> 0 Then note = "One filter could not be restored."
            On Error GoTo 0
        Next i
    End If
    Application.Goto ws.Range(a(1))
    If Len(note) > 0 Then Say note
End Sub

Public Sub Forget_Work_Position()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Forget_Work_Position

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

Private Sub Run_Forget_Work_Position()
    If Len(GetSetting(STORE, "Positions", ActiveWorkbook.FullName, "")) > 0 Then DeleteSetting STORE, "Positions", ActiveWorkbook.FullName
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

Private Function Sh(ByVal shName As String) As Worksheet
    If Not HasSh(shName) Then Fail "Sheet """ & shName & """ was not found. Change the name under Settings if yours is different."
    Set Sh = ActiveWorkbook.Worksheets(shName)
End Function
