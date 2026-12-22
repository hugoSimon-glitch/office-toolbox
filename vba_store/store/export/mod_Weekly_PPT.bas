Attribute VB_Name = "mod_Weekly_PPT"
' @Title: UAT 週報自動產生 PowerPoint
' @Covers: n300_vba_107
' @Summary: 將進度圖、缺陷摘要、風險同決定事項放入指定簡報範本，另存新檔。
' @Category: export
' @App: Excel + PowerPoint
' @Macro: Make_Weekly_Template / Make_Weekly_PPT
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Make_Weekly_Template saves a starter PowerPoint template; change its
' look as you like, or put the same markers into your company template:
' {{DATE}} {{TOTAL}} {{PASSED}} {{FAILED}} {{BLOCKED}} {{NOTRUN}}
' {{PASSRATE}} {{OPENDEFECTS}} {{CRITICAL}} {{TOPDEFECTS}} {{RISKS}}
' {{DECISIONS}} {{CHART}}. Make_Weekly_PPT fills a copy; the template is
' never changed. Risks and decisions come from the Weekly Notes sheet
' (Type = Risk or Decision, Text).
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_NOTES As String = "Weekly Notes"

Private Const MOD_NAME As String = "mod_Weekly_PPT"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Weekly_Template()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Weekly_Template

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

Private Sub Run_Make_Weekly_Template()
    Dim pp As Object, pr As Object, p As String, own As Boolean, i As Long, a As Variant, s As Object
    p = FreePath(OutFolder() & "UAT Weekly Template.pptx")
    a = Array("UAT weekly report", "Week ending {{DATE}}|Cases: {{TOTAL}}|Passed {{PASSED}}, failed {{FAILED}}, blocked {{BLOCKED}}, not run {{NOTRUN}}|Pass rate: {{PASSRATE}}", "Progress by module", "{{CHART}}", "Defects", "Open: {{OPENDEFECTS}} (critical: {{CRITICAL}})|{{TOPDEFECTS}}", "Risks", "{{RISKS}}", "Decisions needed", "{{DECISIONS}}")
    Set pp = PptApp(own)
    On Error GoTo Tidy
    Set pr = pp.Presentations.Add(0)
    For i = 0 To UBound(a) Step 2
        Set s = pr.Slides.Add(i / 2 + 1, 2)
        s.Shapes(1).TextFrame.TextRange.Text = a(i)
        s.Shapes(2).TextFrame.TextRange.Text = Replace(a(i + 1), "|", vbCr)
    Next i
    pr.SaveAs p
    pr.Close
    If own Then PptQuit pp
    Say "Template saved to" & vbCrLf & p
    Exit Sub
Tidy:
    p = Err.Description
    Drop_ pr, pp, own
    Fail "PowerPoint could not make the file: " & p
End Sub

Public Sub Make_Weekly_PPT()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Weekly_PPT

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

Private Sub Run_Make_Weekly_PPT()
    Dim v As Object, m As Object, t As String, p As String, pp As Object, pr As Object, own As Boolean, sl As Object, sp As Object, left_ As Long, charts As Collection, x As Variant, i As Long, j As Long
    Set m = Dict()
    Set v = Figures(m)
    t = PickFile("Choose the PowerPoint template", "*.pptx;*.potx")
    p = FreePath(OutFolder() & "UAT Weekly " & Format$(Date, "yyyy-mm-dd") & ".pptx")
    Set pp = PptApp(own)
    On Error GoTo Tidy
    Set pr = pp.Presentations.Open(t, -1, 0, 0)
    For Each sl In pr.Slides
        Set charts = New Collection
        For Each sp In sl.Shapes
            If sp.HasTable Then
                For i = 1 To sp.Table.Rows.Count
                    For j = 1 To sp.Table.Columns.Count
                        left_ = left_ + FillText(sp.Table.Cell(i, j).Shape, v)
                    Next j
                Next i
            ElseIf sp.HasTextFrame Then
                If InStr(sp.TextFrame.TextRange.Text, "{{CHART}}") > 0 Then charts.Add sp Else left_ = left_ + FillText(sp, v)
            End If
        Next sp
        For Each x In charts
            Bars sl, x, m
        Next x
    Next sl
    pr.SaveAs p, 24
    pr.Close
    If own Then PptQuit pp
    Say "Weekly report saved to" & vbCrLf & p & IIf(left_ > 0, vbCrLf & left_ & " marker(s) were not recognised and are still there.", "")
    Exit Sub
Tidy:
    p = Err.Description
    Drop_ pr, pp, own
    Fail "PowerPoint could not make the file: " & p
End Sub

Private Sub Drop_(ByVal pr As Object, ByVal pp As Object, ByVal own As Boolean)
    On Error Resume Next
    pr.Close
    If own Then PptQuit pp
End Sub

Private Function Figures(ByVal m As Object) As Object
    Dim ws As Worksheet, r As Long, v As Object, n(1 To 5) As Long, a As Variant, k As Long, s As String, opn As Long, crit As Long, top As String, t As Long, lv As Variant
    Set v = Dict()
    Set ws = Sh(SHEET_CASES)
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Case ID")).Value)) > 0 Then
            Select Case Verdict(ws.Cells(r, Col(ws, "Status")).Value)
                Case "Pass": k = 1
                Case "Fail": k = 2
                Case "Blocked": k = 3
                Case Else: k = 4
            End Select
            n(k) = n(k) + 1
            n(5) = n(5) + 1
            s = Txt(ws.Cells(r, Col(ws, "Module")).Value)
            If Len(s) = 0 Then s = "(no module)"
            If Not m.Exists(s) Then m(s) = Array(0, 0, 0, 0, 0)
            a = m(s)
            a(k) = a(k) + 1
            m(s) = a
        End If
    Next r
    Set ws = Sh(SHEET_DEFECTS)
    For Each lv In Array("critical", "high", "")
        For r = 2 To LastRow(ws)
            If Len(Txt(ws.Cells(r, Col(ws, "Defect ID")).Value)) > 0 And Not IsClosed(ws.Cells(r, Col(ws, "Status")).Value) Then
                s = LCase$(Txt(ws.Cells(r, Col(ws, "Severity")).Value))
                If lv = "" Then
                    opn = opn + 1
                    If s = "critical" Then crit = crit + 1
                ElseIf s = lv And t < 5 Then
                    t = t + 1
                    top = top & IIf(t > 1, vbCr, "") & ws.Cells(r, Col(ws, "Defect ID")).Value & " (" & ws.Cells(r, Col(ws, "Severity")).Value & ") " & Txt(Cel(ws, r, Col(ws, "Title", False)))
                End If
            End If
        Next r
    Next lv
    v("DATE") = Format$(Date, "yyyy-mm-dd")
    v("TOTAL") = n(5)
    v("PASSED") = n(1)
    v("FAILED") = n(2)
    v("BLOCKED") = n(3)
    v("NOTRUN") = n(4)
    v("PASSRATE") = IIf(n(1) + n(2) = 0, "-", Format$(n(1) / WorksheetFunction.Max(1, n(1) + n(2)), "0%"))
    v("OPENDEFECTS") = opn
    v("CRITICAL") = crit
    v("TOPDEFECTS") = IIf(Len(top) > 0, top, "No open critical or high defect")
    v("RISKS") = Notes("Risk")
    v("DECISIONS") = Notes("Decision")
    Set Figures = v
End Function

Private Function Notes(ByVal kind As String) As String
    Dim ws As Worksheet, r As Long
    If HasSh(SHEET_NOTES) Then
        Set ws = Sh(SHEET_NOTES)
        For r = 2 To LastRow(ws)
            If StrComp(Txt(ws.Cells(r, Col(ws, "Type")).Value), kind, vbTextCompare) = 0 Then Notes = Notes & IIf(Len(Notes) > 0, vbCr, "") & Replace(Txt(ws.Cells(r, Col(ws, "Text")).Value), vbLf, " ")
        Next r
    End If
    If Len(Notes) = 0 Then Notes = "None"
End Function

Private Function FillText(ByVal sp As Object, ByVal v As Object) As Long
    ' Replaces markers and keeps the template's formatting; returns markers left over
    Dim k As Variant, guard As Long
    For Each k In v.Keys
        guard = 0
        Do While InStr(sp.TextFrame.TextRange.Text, "{{" & k & "}}") > 0 And guard < 20
            sp.TextFrame.TextRange.Replace "{{" & k & "}}", CStr(v(k))
            guard = guard + 1
        Loop
    Next k
    FillText = UBound(Split(sp.TextFrame.TextRange.Text & " ", "{{"))
End Function

Private Sub Bars(ByVal sl As Object, ByVal sp As Object, ByVal m As Object)
    ' Stacked bars drawn as shapes, so they can be edited on the slide
    Dim l As Double, t As Double, w_ As Double, h As Double, rowH As Double, k As Variant, i As Long, j As Long, x As Double, a As Variant, tot As Long, b As Object
    l = sp.Left
    t = sp.Top
    w_ = sp.Width
    h = sp.Height
    sp.TextFrame.TextRange.Text = "" ' a filled placeholder would leave an empty box behind
    sp.Delete
    If m.Count = 0 Then Exit Sub
    rowH = WorksheetFunction.Min((h - 24) / m.Count, 36)
    For Each k In m.Keys
        a = m(k)
        tot = a(1) + a(2) + a(3) + a(4)
        Label sl, k, l, t + i * rowH, w_ * 0.25, rowH
        x = l + w_ * 0.25
        For j = 1 To 4
            If a(j) > 0 Then
                Set b = sl.Shapes.AddShape(1, x, t + i * rowH + rowH * 0.15, w_ * 0.6 * a(j) / tot, rowH * 0.7)
                b.Fill.ForeColor.RGB = Choose(j, 5287936, 5263615, 49407, 12566463)
                b.Line.Visible = 0
                x = x + w_ * 0.6 * a(j) / tot
            End If
        Next j
        Label sl, a(1) & " / " & tot, x + 4, t + i * rowH, w_ * 0.14, rowH
        i = i + 1
    Next k
    Label sl, "Green passed, red failed, amber blocked, grey not run. Number = passed / total.", l, t + i * rowH + 2, w_, 20
End Sub

Private Sub Label(ByVal sl As Object, ByVal s As String, ByVal l As Double, ByVal t As Double, ByVal w_ As Double, ByVal h As Double)
    With sl.Shapes.AddTextbox(1, l, t, w_, h).TextFrame
        .WordWrap = -1
        .TextRange.Text = s
        .TextRange.Font.Size = 12
    End With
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

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
End Function

Private Function PickFile(ByVal title As String, ByVal exts As String) As String
    ' exts like "*.xlsx;*.csv"
    With Application.FileDialog(3)
        .title = title
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Files", exts
        If .Show <> -1 Then Fail ""
        PickFile = .SelectedItems(1)
    End With
End Function

Private Function PickFolder(ByVal title As String) As String
    With Application.FileDialog(4)
        .title = title
        If .Show <> -1 Then Fail ""
        PickFolder = .SelectedItems(1)
    End With
    If Right$(PickFolder, 1) <> "\" Then PickFolder = PickFolder & "\"
End Function

Private Function OutFolder() As String
    ' Folder of this workbook; asks when it is unsaved or online
    OutFolder = ActiveWorkbook.Path
    If Len(OutFolder) = 0 Or LCase$(Left$(OutFolder, 4)) = "http" Then
        OutFolder = PickFolder("Choose the output folder")
    Else
        OutFolder = OutFolder & "\"
    End If
End Function

Private Function FreePath(ByVal p As String) As String
    ' Adds (2), (3)... so an existing file is never overwritten
    Dim k As Long, dot As Long, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FreePath = p
    dot = InStrRev(p, ".")
    If dot <= InStrRev(p, "\") Then dot = Len(p) + 1
    k = 1
    Do While fso.FileExists(FreePath) Or fso.FolderExists(FreePath)
        k = k + 1
        FreePath = Left$(p, dot - 1) & " (" & k & ")" & Mid$(p, dot)
    Loop
End Function

Private Function PptApp(ByRef own As Boolean) As Object
    ' own = True when this macro started PowerPoint
    On Error Resume Next
    Set PptApp = GetObject(, "PowerPoint.Application")
    On Error GoTo 0
    own = PptApp Is Nothing
    If own Then Set PptApp = CreateObject("PowerPoint.Application")
End Function

Private Sub PptQuit(ByVal pp As Object)
    ' Closes PowerPoint only when no presentation is open
    If pp.Presentations.Count = 0 Then pp.Quit
End Sub
