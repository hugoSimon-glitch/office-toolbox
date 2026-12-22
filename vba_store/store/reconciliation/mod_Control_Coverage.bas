Attribute VB_Name = "mod_Control_Coverage"
' @Title: 控制點與測試個案對照檢查
' @Covers: n300_vba_104
' @Summary: 將內部控制點對返個案同證據，列出未測試、測試失敗同缺乏證據控制。
' @Category: reconciliation
' @App: Excel
' @Macro: Check_Control_Coverage
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs Controls (Control ID, Control, Case IDs separated by ;) and the
' Cases sheet (Case ID, Status, Evidence). Each control is marked Tested,
' Failed, Not finished, No evidence, or Not covered.
'==============================================================

' ---- Settings ----
Private Const SHEET_CTRL As String = "Controls"
Private Const SHEET_CASES As String = "Cases"

Private Const MOD_NAME As String = "mod_Control_Coverage"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Control_Coverage()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Control_Coverage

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

Private Sub Run_Check_Control_Coverage()
    Dim ws As Worksheet, cs As Worksheet, m As Object, r As Long, p As Variant, id As String, s As String, d As String, cR As Long, cD As Long, n As Long, bad As Long, st As String, k As Long, miss As String, ne As String, f As String, w_ As String
    Set ws = Sh(SHEET_CTRL)
    Set cs = Sh(SHEET_CASES)
    Set m = Dict()
    For r = 2 To LastRow(cs)
        id = Txt(cs.Cells(r, Col(cs, "Case ID")).Value)
        If Len(id) > 0 Then m(id) = r
    Next r
    cR = AddCol(ws, "Coverage")
    cD = AddCol(ws, "Coverage Detail")
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Control ID")).Value)) > 0 Then
            n = n + 1
            k = 0
            miss = ""
            ne = ""
            f = ""
            w_ = ""
            For Each p In Split(Replace(Replace(Txt(ws.Cells(r, Col(ws, "Case IDs")).Value), ",", ";"), vbLf, ";"), ";")
                id = Trim$(p)
                If Len(id) > 0 Then
                    k = k + 1
                    If Not m.Exists(id) Then
                        miss = miss & " " & id
                    Else
                        st = Verdict(cs.Cells(m(id), Col(cs, "Status")).Value)
                        If st = "Fail" Then f = f & " " & id
                        If st = "Not Run" Or st = "Blocked" Then w_ = w_ & " " & id
                        If st = "Pass" And Len(Txt(Cel(cs, m(id), Col(cs, "Evidence", False)))) = 0 Then ne = ne & " " & id
                    End If
                End If
            Next p
            If k = 0 Then
                s = "Not covered"
            ElseIf Len(f) > 0 Then
                s = "Failed"
            ElseIf Len(miss) > 0 Or Len(w_) > 0 Then
                s = "Not finished"
            ElseIf Len(ne) > 0 Then
                s = "No evidence"
            Else
                s = "Tested"
            End If
            d = IIf(Len(f) > 0, "Failed:" & f & ". ", "") & IIf(Len(w_) > 0, "Not finished:" & w_ & ". ", "") & IIf(Len(miss) > 0, "Case not found:" & miss & ". ", "") & IIf(Len(ne) > 0, "No evidence:" & ne & ".", "")
            ws.Cells(r, cR).Value = s
            ws.Cells(r, cD).Value = Trim$(d)
            ws.Cells(r, cR).Interior.Color = IIf(s = "Tested", 13561798, IIf(s = "Failed" Or s = "Not covered", 13551615, 10284031))
            If s <> "Tested" Then bad = bad + 1
        End If
    Next r
    ws.Columns(cD).ColumnWidth = 50
    Say n & " control(s), " & bad & " not fully tested."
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
