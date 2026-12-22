Attribute VB_Name = "mod_Blocked_Impact"
' @Title: 阻塞個案連帶影響標示
' @Covers: n300_vba_040
' @Summary: 一個前置個案阻塞時，標示所有依賴個案為受影響，並列出原因。
' @Category: closing
' @App: Excel
' @Macro: Mark_Blocked_Impact
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Uses the Depends On column (Case IDs separated by ;). When a case is
' Blocked or Fail, every case that depends on it, directly or through
' others, is marked in the Impact column with the cause.
' Loops in Depends On are handled and do not hang the macro.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"

Private Const MOD_NAME As String = "mod_Blocked_Impact"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Mark_Blocked_Impact()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Mark_Blocked_Impact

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

Private Sub Run_Mark_Blocked_Impact()
    Dim ws As Worksheet, r As Long, cI As Long, n As Long, why As Object, id As String, d As Variant, again As Boolean, src As String, x As String
    Set ws = Sh(SHEET_CASES)
    cI = AddCol(ws, "Impact")
    Set why = Dict()
    For r = 2 To LastRow(ws)
        x = Verdict(ws.Cells(r, Col(ws, "Status")).Value)
        id = Txt(ws.Cells(r, Col(ws, "Case ID")).Value)
        If (x = "Blocked" Or x = "Fail") And Len(id) > 0 Then why(id) = id & " is " & x
        ws.Cells(r, cI).ClearContents
        ws.Cells(r, cI).Interior.Pattern = xlNone
    Next r
    Do
        again = False
        For r = 2 To LastRow(ws)
            id = Txt(ws.Cells(r, Col(ws, "Case ID")).Value)
            If Len(id) > 0 And Not why.Exists(id) And Verdict(ws.Cells(r, Col(ws, "Status")).Value) <> "Pass" Then
                For Each d In Split(Replace(Txt(ws.Cells(r, Col(ws, "Depends On")).Value), ",", ";"), ";")
                    If Not why.Exists(id) And why.Exists(Trim$(d)) Then
                        src = why(Trim$(d))
                        why(id) = src & IIf(InStr(src, Trim$(d) & " is ") = 1, "", IIf(InStr(src, ", via ") > 0, " > ", ", via ") & Trim$(d))
                        ws.Cells(r, cI).Value = why(id)
                        ws.Cells(r, cI).Interior.Color = 10284031
                        n = n + 1
                        again = True
                    End If
                Next d
            End If
        Next r
    Loop While again
    ws.Columns(cI).AutoFit
    Say n & " case(s) cannot be tested yet because an earlier case is blocked or failed."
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
