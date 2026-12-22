Attribute VB_Name = "mod_Defect_Close_Check"
' @Title: 缺陷關閉前檢查對話框
' @Covers: n300_vba_059
' @Summary: 關閉前確認修復版本、重測結果、測試員同證據齊全，唔齊就阻止更改。
' @Category: reconciliation
' @App: Excel
' @Macro: Close_Defects
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Use Close_Defects instead of typing Closed. For each selected defect
' it checks the fix version, a passed retest, the retester's name and
' evidence. Only complete ones are closed, with today's date; the others
' stay as they are and the message says what is missing.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"

Private Const MOD_NAME As String = "mod_Defect_Close_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Close_Defects()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Close_Defects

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

Private Sub Run_Close_Defects()
    Dim ws As Worksheet, r As Variant, n As Long, s As String, all_ As String, x As String
    Set ws = Sh(SHEET_DEFECTS)
    For Each r In SelRows(ws)
        s = ""
        If Len(Txt(Cel(ws, r, Col(ws, "Fix Version", False)))) = 0 Then s = s & ", fix version"
        x = Verdict(Cel(ws, r, Col(ws, "Retest", False)))
        If x = "Not Run" Then x = Verdict(Cel(ws, r, Col(ws, "Last Retest", False)))
        If x <> "Pass" Then s = s & ", passed retest"
        If Len(Txt(Cel(ws, r, Col(ws, "Retested By", False)))) = 0 Then s = s & ", Retested By"
        If Len(Txt(Cel(ws, r, Col(ws, "Evidence", False)))) = 0 Then s = s & ", evidence"
        If Len(s) > 0 Then
            all_ = all_ & vbCrLf & Txt(ws.Cells(r, Col(ws, "Defect ID")).Value) & ": " & Mid$(s, 3)
        ElseIf Not IsClosed(ws.Cells(r, Col(ws, "Status")).Value) Then
            ws.Cells(r, Col(ws, "Status")).Value = "Closed"
            ws.Cells(r, AddCol(ws, "Closed")).Value = Date
            n = n + 1
        End If
    Next r
    Say n & " defect(s) closed." & IIf(Len(all_) > 0, vbCrLf & "Not closed, still missing:" & all_, "")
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

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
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

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function

Private Function SelRows(ByVal ws As Worksheet) As Collection
    ' Visible data rows covered by the selection on this sheet
    Dim a As Range, r As Long, n As Long, seen As Object
    Set SelRows = New Collection
    If TypeName(Selection) <> "Range" Then Fail "Select one or more rows on sheet """ & ws.Name & """ first."
    If Not Selection.Worksheet Is ws Then Fail "Go to sheet """ & ws.Name & """ and select the rows first."
    Set seen = Dict()
    n = LastRow(ws)
    For Each a In Selection.Areas
        For r = a.Row To WorksheetFunction.Min(a.Row + a.Rows.Count - 1, n)
            If r > 1 And Not seen.Exists(r) Then
                If Not ws.Rows(r).Hidden Then SelRows.Add r
                seen(r) = 1
            End If
        Next r
    Next a
    If SelRows.Count = 0 Then Fail "No data row is selected on sheet """ & ws.Name & """."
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
