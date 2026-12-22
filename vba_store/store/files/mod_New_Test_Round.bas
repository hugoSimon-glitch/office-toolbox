Attribute VB_Name = "mod_New_Test_Round"
' @Title: 開始新一輪測試並封存舊結果
' @Covers: n300_vba_039
' @Summary: 將目前結果存為新輪次工作表，再清空執行欄，保留個案、步驟同舊證據連結。
' @Category: files
' @App: Excel
' @Macro: Start_New_Round
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Keeps the current results as "Round N" sheets (cases and steps), then
' clears the result columns so the next round can start. Evidence links
' stay in the round sheets. You are asked before anything is cleared.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_STEPS As String = "Steps"
Private Const CLEAR_COLS As String = "Status,Executed On,Actual Result,Evidence,Actual Minutes,Evidence Check"

Private Const MOD_NAME As String = "mod_New_Test_Round"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Start_New_Round()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Start_New_Round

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

Private Sub Run_Start_New_Round()
    Dim ws As Worksheet, n As Long, h As Variant, c As Long, last As Long
    Set ws = Sh(SHEET_CASES)
    n = 1
    Do While HasSh("Round " & n)
        n = n + 1
    Loop
    If Not Yes("Save the current results as ""Round " & n & """ and clear the result columns for the next round?") Then Exit Sub
    Archive ws, "Round " & n
    If HasSh(SHEET_STEPS) Then Archive Sh(SHEET_STEPS), "Round " & n & " Steps"
    last = LastRow(ws)
    For Each h In Split(CLEAR_COLS, ",")
        c = Col(ws, h, False)
        If c > 0 And last > 1 Then
            ws.Cells(2, c).Resize(last - 1).Hyperlinks.Delete
            ws.Cells(2, c).Resize(last - 1).ClearContents
            ws.Cells(2, c).Resize(last - 1).Interior.Pattern = xlNone
        End If
    Next h
    If HasSh(SHEET_STEPS) Then
        c = Col(Sh(SHEET_STEPS), "Result", False)
        If c > 0 And LastRow(Sh(SHEET_STEPS)) > 1 Then Sh(SHEET_STEPS).Cells(2, c).Resize(LastRow(Sh(SHEET_STEPS)) - 1).ClearContents
    End If
    Application.Goto ws.Range("A1")
    Say "Results kept on sheet ""Round " & n & """. You can start round " & n + 1 & "."
End Sub

Private Sub Archive(ByVal ws As Worksheet, ByVal nm As String)
    If ws.FilterMode Then ws.ShowAllData
    ws.Copy After:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count)
    ActiveSheet.Name = nm
    ActiveSheet.UsedRange.Value = ActiveSheet.UsedRange.Value
    ActiveSheet.Tab.Color = 12566463
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Yes(ByVal msg As String) As Boolean
    Yes = (MsgBox(msg, vbYesNo + vbQuestion, MOD_NAME) = vbYes)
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
