Attribute VB_Name = "mod_Next_Case"
' @Title: 下一個未執行個案導航
' @Covers: n300_vba_037
' @Summary: 按優先級跳到自己下一個未執行個案，同時篩走已完成同阻塞項目。
' @Category: files
' @App: Excel
' @Macro: Go_Next_Case
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Jumps to your next case that has not been run, highest priority first.
' Finished and blocked cases are skipped, and so are cases whose
' Depends On case has not passed yet. Your name is asked once.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"

Private Const MOD_NAME As String = "mod_Next_Case"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Go_Next_Case()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Go_Next_Case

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

Private Sub Run_Go_Next_Case()
    Dim ws As Worksheet, r As Long, who As String, best As Long, p As Long, bp As Long, cT As Long, st As Object, left_ As Long, d As Variant, ok As Boolean
    Static me_ As String
    Set ws = Sh(SHEET_CASES)
    cT = Col(ws, "Tester")
    If Len(me_) = 0 Then me_ = Ask("Tester name:", Application.UserName)
    who = me_
    Set st = Dict()
    For r = 2 To LastRow(ws)
        st(Txt(ws.Cells(r, Col(ws, "Case ID")).Value)) = Verdict(ws.Cells(r, Col(ws, "Status")).Value)
    Next r
    bp = 99
    For r = 2 To LastRow(ws)
        If StrComp(Txt(ws.Cells(r, cT).Value), who, vbTextCompare) = 0 And Verdict(ws.Cells(r, Col(ws, "Status")).Value) = "Not Run" Then
            left_ = left_ + 1
            ok = True
            For Each d In Split(Txt(Cel(ws, r, Col(ws, "Depends On", False))), ";")
                If Len(Trim$(d)) > 0 Then ok = ok And (st(Trim$(d)) = "Pass")
            Next d
            Select Case LCase$(Left$(Txt(Cel(ws, r, Col(ws, "Priority", False))), 1))
                Case "c", "1": p = 1
                Case "h", "2": p = 2
                Case "m", "3": p = 3
                Case Else: p = 4
            End Select
            If ok And p < bp Then
                best = r
                bp = p
            End If
        End If
    Next r
    If best = 0 Then
        If left_ > 0 Then Fail left_ & " case(s) are left for " & who & ", but they wait for other cases."
        who = me_
        me_ = ""
        Fail "No case is left for " & who & "."
    End If
    If ws.Rows(best).Hidden And ws.FilterMode Then ws.ShowAllData
    Application.Goto ws.Cells(best, 1)
    Application.StatusBar = left_ & " case(s) left for " & who
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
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

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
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
