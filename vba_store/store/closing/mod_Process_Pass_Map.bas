Attribute VB_Name = "mod_Process_Pass_Map"
' @Title: 業務流程端到端通過率圖
' @Covers: n300_vba_111
' @Summary: 按採購至付款、訂單至收款等流程排出各步驟燈號，一個步驟失敗就顯示整條流程未通過。
' @Category: closing
' @App: Excel
' @Macro: Draw_Process_Map
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs a Processes sheet: Process, Step, Step Name, Case IDs (separated
' by ;). Draws one line per process with a coloured box per step. One
' failed step makes the whole process Failed; it is Passed only when
' every case of every step passed.
'==============================================================

' ---- Settings ----
Private Const SHEET_PROC As String = "Processes"
Private Const SHEET_CASES As String = "Cases"

Private Const MOD_NAME As String = "mod_Process_Pass_Map"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Draw_Process_Map()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Draw_Process_Map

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

Private Sub Run_Draw_Process_Map()
    Dim ps As Worksheet, cs As Worksheet, o As Worksheet, m As Object, ln_ As Object, nx As Object, r As Long, s As String, p As Variant, st As String, v As String, k As Long, bad As Object, op As Object, n(0 To 1) As Long, wide_ As Long
    Set ps = Sh(SHEET_PROC)
    Set cs = Sh(SHEET_CASES)
    Set m = Dict()
    Set ln_ = Dict()
    Set nx = Dict()
    Set bad = Dict()
    Set op = Dict()
    For r = 2 To LastRow(cs)
        m(Txt(cs.Cells(r, Col(cs, "Case ID")).Value)) = Verdict(cs.Cells(r, Col(cs, "Status")).Value)
    Next r
    Set o = NewSh("Process Map")
    o.Range("A1").Value = "Process"
    o.Range("B1").Value = "Overall"
    o.Range("C1").Value = "Steps (in sheet order)"
    o.Rows(1).Font.Bold = True
    k = 1
    For r = 2 To LastRow(ps)
        s = Txt(ps.Cells(r, Col(ps, "Process")).Value)
        If Len(s) > 0 Then
            If Not ln_.Exists(s) Then
                k = k + 1
                ln_(s) = k
                nx(s) = 3
                o.Cells(k, 1).Value = s
            End If
            st = ""
            For Each p In Split(Replace(Txt(ps.Cells(r, Col(ps, "Case IDs")).Value), ",", ";"), ";")
                If Len(Trim$(p)) > 0 Then
                    v = "Not Run"
                    If m.Exists(Trim$(p)) Then v = m(Trim$(p))
                    If v = "Fail" Or st = "Fail" Then
                        st = "Fail"
                    ElseIf v = "Blocked" Or st = "Blocked" Then
                        st = "Blocked"
                    ElseIf v = "Not Run" Or st = "Not Run" Then
                        st = "Not Run"
                    Else
                        st = "Pass"
                    End If
                End If
            Next p
            If Len(st) = 0 Then st = "No case"
            If st = "Fail" Then bad(s) = 1
            If st <> "Pass" Then op(s) = 1
            With o.Cells(ln_(s), nx(s))
                .Value = Txt(ps.Cells(r, Col(ps, "Step Name")).Value) & vbLf & st
                .Interior.Color = IIf(st = "Pass", 13561798, IIf(st = "Fail", 8420607, IIf(st = "Blocked", 10284031, 14277081)))
            End With
            nx(s) = nx(s) + 1
            If nx(s) > wide_ Then wide_ = nx(s)
        End If
    Next r
    If k = 1 Then Fail "There are no processes."
    For Each p In ln_.Keys
        With o.Cells(ln_(p), 2)
            .Value = IIf(bad.Exists(p), "Failed", IIf(op.Exists(p), "Not finished", "Passed"))
            .Interior.Color = IIf(bad.Exists(p), 8420607, IIf(op.Exists(p), 10284031, 13561798))
            .Font.Bold = True
        End With
        If bad.Exists(p) Then n(1) = n(1) + 1
        If Not op.Exists(p) Then n(0) = n(0) + 1
    Next p
    With o.Range("A2").Resize(k - 1, wide_ - 1)
        .WrapText = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Color = vbWhite
        .RowHeight = 36
    End With
    o.Columns(1).ColumnWidth = 24
    o.Range(o.Columns(2), o.Columns(wide_)).ColumnWidth = 18
    Freeze o, 1, 2
    Say ln_.Count & " process(es): " & n(0) & " passed end to end, " & n(1) & " failed."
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

Private Sub Freeze(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long)
    ' Freezes the top rows / left columns; ignored when the window cannot do it
    If Not ActiveSheet Is ws Then Exit Sub
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = r
    ActiveWindow.SplitColumn = c
    ActiveWindow.FreezePanes = True
End Sub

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
