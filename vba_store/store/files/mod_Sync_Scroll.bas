Attribute VB_Name = "mod_Sync_Scroll"
' @Title: 同類工作表同步捲動檢視
' @Covers: n300_vba_127
' @Summary: 並排開啟兩張表同步捲動，方便人手比較，完成後還原視窗。
' @Category: files
' @App: Excel
' @Macro: Start_Side_By_Side / Stop_Side_By_Side
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Shows two sheets of this workbook side by side and scrolls them
' together. Type the name of the second sheet. Stop_Side_By_Side closes
' the extra window again. No data is changed.
'==============================================================

Private Const MOD_NAME As String = "mod_Sync_Scroll"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Start_Side_By_Side()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Start_Side_By_Side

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

Private Sub Run_Start_Side_By_Side()
    Dim wb As Workbook, a As Worksheet, s As String, x As Worksheet, def As String
    Set wb = ActiveWorkbook
    Set a = ActiveSheet
    If wb.Windows.Count > 1 Then Fail "This workbook already has more than one window. Run Stop_Side_By_Side first."
    For Each x In wb.Worksheets
        If Not x Is a And x.Visible = xlSheetVisible And Len(def) = 0 Then def = x.Name
    Next x
    s = Ask("Compare """ & a.Name & """ with sheet:", def)
    Set x = Sh(s)
    If x.Visible <> xlSheetVisible Then Fail "Sheet """ & s & """ is hidden."
    wb.NewWindow
    Application.Goto x.Range("A1"), True
    On Error Resume Next
    Application.Windows.CompareSideBySideWith wb.Windows(2).Caption
    Application.Windows.SyncScrollingSideBySide = True
    Application.Windows.ResetPositionsSideBySide
    If Err.Number <> 0 Then
        On Error GoTo 0
        Application.Windows.Arrange xlArrangeStyleVertical, True
        Say "The two windows are side by side. If they do not scroll together, turn on View, Synchronous Scrolling."
    End If
End Sub

Public Sub Stop_Side_By_Side()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Stop_Side_By_Side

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

Private Sub Run_Stop_Side_By_Side()
    Dim wb As Workbook, i As Long
    Set wb = ActiveWorkbook
    On Error Resume Next
    Application.Windows.BreakSideBySide
    On Error GoTo 0
    For i = wb.Windows.Count To 2 Step -1
        wb.Windows(i).Close
    Next i
    wb.Windows(1).WindowState = xlMaximized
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

Private Function Sh(ByVal shName As String) As Worksheet
    If Not HasSh(shName) Then Fail "Sheet """ & shName & """ was not found. Change the name under Settings if yours is different."
    Set Sh = ActiveWorkbook.Worksheets(shName)
End Function
