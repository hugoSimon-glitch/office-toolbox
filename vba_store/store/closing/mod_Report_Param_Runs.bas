Attribute VB_Name = "mod_Report_Param_Runs"
' @Title: 報表參數組合執行記錄
' @Covers: n300_vba_079
' @Summary: 按公司、期間同部門產生參數組合，記錄每次報表時間、檔案同結果。
' @Category: closing
' @App: Excel
' @Macro: Build_Report_Runs / Log_Report_Run
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Put the values to test on the Report Parameters sheet, one parameter
' per column (Company, Period, Department ...). Build_Report_Runs makes
' one row per combination on Report Runs. Select a row and run
' Log_Report_Run to record time, output file and result.
'==============================================================

' ---- Settings ----
Private Const SHEET_PARAM As String = "Report Parameters"
Private Const SHEET_RUNS As String = "Report Runs"
Private Const MAX_RUNS As Long = 2000

Private Const MOD_NAME As String = "mod_Report_Param_Runs"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Build_Report_Runs()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Build_Report_Runs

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

Private Sub Run_Build_Report_Runs()
    Dim p As Worksheet, o As Worksheet, c As Long, n As Long, i As Long, k As Long, tot As Double, rep As Double, r As Long, a() As Variant, cnt() As Long, m As Long, line_ As Variant, x As String
    Set p = Sh(SHEET_PARAM)
    n = LastCol(p)
    ReDim cnt(1 To n)
    tot = 1
    For c = 1 To n
        cnt(c) = p.Cells(p.Rows.Count, c).End(xlUp).Row - 1
        If cnt(c) < 1 Then Fail "Column """ & Txt(p.Cells(1, c).Value) & """ has no values."
        tot = tot * cnt(c)
    Next c
    If tot > MAX_RUNS Then Fail Format$(tot, "#,##0") & " combinations are too many (limit " & MAX_RUNS & ")."
    Set o = NewSh(SHEET_RUNS)
    o.Cells(1, 1).Value = "Run"
    For c = 1 To n
        o.Cells(1, c + 1).Value = p.Cells(1, c).Value
    Next c
    For c = 1 To 5
        o.Cells(1, n + 1 + c).Value = Array("Report", "Run On", "Output File", "Result", "Remarks")(c - 1)
    Next c
    o.Rows(1).Font.Bold = True
    For k = 0 To tot - 1
        o.Cells(k + 2, 1).Value = k + 1
        rep = tot
        For c = 1 To n
            rep = rep / cnt(c)
            r = (Int(k / rep) Mod cnt(c)) + 2
            If VarType(p.Cells(r, c).Value) = vbString Then o.Cells(k + 2, c + 1).NumberFormat = "@" Else o.Cells(k + 2, c + 1).NumberFormat = p.Cells(r, c).NumberFormat
            o.Cells(k + 2, c + 1).Value = p.Cells(r, c).Value
        Next c
    Next k
    Drop o.Cells(2, n + 5).Resize(tot), "Pass,Fail,Blocked"
    o.Columns.AutoFit
    Say tot & " run(s) are listed."
End Sub

Public Sub Log_Report_Run()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Log_Report_Run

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

Private Sub Run_Log_Report_Run()
    Dim o As Worksheet, r As Long, res As String
    Set o = ActiveSheet
    r = SelRows(o)(1)
    res = Verdict(Ask("Result (Pass, Fail or Blocked):", "Pass"))
    If res = "Not Run" Then Fail "Type Pass, Fail or Blocked."
    o.Cells(r, Col(o, "Output File")).Value = Ask("Output file name (may be blank):")
    o.Cells(r, Col(o, "Run On")).Value = Now
    o.Cells(r, Col(o, "Run On")).NumberFormat = "yyyy-mm-dd hh:mm"
    o.Cells(r, Col(o, "Result")).Value = res
    o.Cells(r, Col(o, "Result")).Interior.Color = IIf(res = "Pass", 13561798, IIf(res = "Fail", 13551615, 10284031))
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

Private Sub Drop(ByVal rng As Range, ByVal list As String)
    ' Drop-down list; existing values stay
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=list
        .IgnoreBlank = True
        .ErrorMessage = "Please choose a value from the list."
    End With
End Sub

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
