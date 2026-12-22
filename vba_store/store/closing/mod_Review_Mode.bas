Attribute VB_Name = "mod_Review_Mode"
' @Title: 個案審閱模式切換
' @Covers: n300_vba_011
' @Summary: 切換審閱模式時顯示意見欄同鎖定步驟，完成後隱藏審閱欄並記錄審閱人。
' @Category: closing
' @App: Excel
' @Macro: Toggle_Review_Mode
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Run Toggle_Review_Mode once to start a review: the Review Comment,
' Reviewer and Review Date columns appear and the rest is locked.
' Run it again to finish: new comments get your name and today's date,
' the review columns are hidden and the lock is removed.
' The lock has no password; it only prevents accidental changes.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"

Private Const MOD_NAME As String = "mod_Review_Mode"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Toggle_Review_Mode()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Toggle_Review_Mode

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

Private Sub Run_Toggle_Review_Mode()
    Dim ws As Worksheet, cC As Long, cW As Long, cD As Long, r As Long, n As Long, who As String, on_ As Boolean
    Set ws = Sh(SHEET_CASES)
    on_ = ws.ProtectContents
    If on_ Then ws.Unprotect
    cC = AddCol(ws, "Review Comment")
    cW = AddCol(ws, "Reviewer")
    cD = AddCol(ws, "Review Date")
    If Not on_ Then
        ws.Columns(cC).Hidden = False
        ws.Columns(cW).Hidden = False
        ws.Columns(cD).Hidden = False
        ws.Columns(cC).ColumnWidth = 40
        ws.Cells.Locked = True
        ws.Cells(2, cC).Resize(ws.Rows.Count - 1).Locked = False
        ws.Protect AllowFiltering:=True, AllowFormattingColumns:=True
        Say "Review mode is ON. Only the Review Comment column can be typed in."
    Else
        who = Ask("Reviewer name:", Application.UserName)
        For r = 2 To LastRow(ws)
            If Len(Txt(ws.Cells(r, cC).Value)) > 0 And Len(Txt(ws.Cells(r, cW).Value)) = 0 Then
                ws.Cells(r, cW).Value = who
                ws.Cells(r, cD).Value = Date
                n = n + 1
            End If
        Next r
        ws.Columns(cC).Hidden = True
        ws.Columns(cW).Hidden = True
        ws.Columns(cD).Hidden = True
        Say "Review mode is OFF. " & n & " new comment(s) recorded for " & who & "."
    End If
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

Private Function AddCol(ByVal ws As Worksheet, ByVal head As String) As Long
    ' Like Col, but adds the header at the right when it is missing
    AddCol = Col(ws, head, False)
    If AddCol = 0 Then
        AddCol = LastCol(ws)
        If Len(Txt(ws.Cells(1, AddCol).Value)) > 0 Then AddCol = AddCol + 1
        ws.Cells(1, AddCol).Value = head
        ws.Cells(1, AddCol).Font.Bold = True
    End If
End Function
