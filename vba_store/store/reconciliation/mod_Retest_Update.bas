Attribute VB_Name = "mod_Retest_Update"
' @Title: 重測完成自動更新缺陷狀態
' @Covers: n300_vba_055
' @Summary: 重測通過後將缺陷改為待關閉，重測失敗則改為重開並增加次數。
' @Category: reconciliation
' @App: Excel
' @Macro: Apply_Retest_Results
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Fill the Retest column on the Defects sheet with Pass or Fail and run.
' Pass moves the defect to Ready to Close. Fail moves it to Reopened and
' adds 1 to Reopen Count. The result is noted in Comments and the Retest
' cell is emptied, so running twice never counts twice.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const PASS_STATUS As String = "Ready to Close"
Private Const FAIL_STATUS As String = "Reopened"

Private Const MOD_NAME As String = "mod_Retest_Update"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Apply_Retest_Results()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Apply_Retest_Results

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

Private Sub Run_Apply_Retest_Results()
    Dim ws As Worksheet, r As Long, cT As Long, cS As Long, cN As Long, cC As Long, x As String, p As Long, f As Long, skip As Long, cL As Long
    Set ws = Sh(SHEET_DEFECTS)
    cT = Col(ws, "Retest")
    cS = Col(ws, "Status")
    cN = AddCol(ws, "Reopen Count")
    cC = AddCol(ws, "Comments")
    cL = AddCol(ws, "Last Retest")
    For r = 2 To LastRow(ws)
        x = Verdict(ws.Cells(r, cT).Value)
        If x = "Pass" Or x = "Fail" Then
            If IsClosed(ws.Cells(r, cS).Value) And x = "Pass" Then
                skip = skip + 1
            Else
                ws.Cells(r, cS).Value = IIf(x = "Pass", PASS_STATUS, FAIL_STATUS)
                If x = "Fail" Then
                    ws.Cells(r, cN).Value = Num(ws.Cells(r, cN).Value) + 1
                    f = f + 1
                Else
                    p = p + 1
                End If
                ws.Cells(r, cC).Value = Txt(ws.Cells(r, cC).Value) & IIf(Len(Txt(ws.Cells(r, cC).Value)) > 0, vbLf, "") & "[" & Format$(Date, "yyyy-mm-dd") & " " & Application.UserName & "] Retest: " & x
                ws.Cells(r, cL).Value = x
                ws.Cells(r, cT).ClearContents
            End If
        End If
    Next r
    Say p & " passed (" & PASS_STATUS & "), " & f & " failed (" & FAIL_STATUS & "), " & skip & " already closed."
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

Private Function Verdict(ByVal v As Variant) As String
    ' Pass / Fail / Blocked / Not Run, English or Chinese
    Dim s As String
    s = LCase$(Txt(v))
    Select Case s
        Case "pass", "passed", "ok", "p", ChrW(&H901A) & ChrW(&H904E): Verdict = "Pass"
        Case "fail", "failed", "f", ChrW(&H5931) & ChrW(&H6557): Verdict = "Fail"
        Case "blocked", "block", "b", ChrW(&H963B) & ChrW(&H585E): Verdict = "Blocked"
        Case Else: Verdict = "Not Run"
    End Select
End Function

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
End Function
