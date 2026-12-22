Attribute VB_Name = "mod_Case_To_Defect"
' @Title: 由失敗個案一鍵建立缺陷列
' @Covers: n300_vba_046
' @Summary: 將個案編號、步驟、預期同實際結果複製到缺陷表，產生新編號並回填連結。
' @Category: closing
' @App: Excel
' @Macro: Create_Defects
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select failed cases and run. Each gets a new row on the Defects sheet
' with the module, steps, expected and actual result, environment and
' evidence copied over, and the new Defect ID is written back to the
' case. Cases that already have a defect are skipped.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_STEPS As String = "Steps"
Private Const SHEET_DEFECTS As String = "Defects"
Private Const HEADS As String = "Defect ID,Case ID,Module,Title,Type,Severity,Priority,Status,Owner,Vendor,Opened,Due,Closed,Environment,Steps,Expected,Actual,Evidence,Fix Version,Retest,Reopen Count,Comments"

Private Const MOD_NAME As String = "mod_Case_To_Defect"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Create_Defects()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Create_Defects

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

Private Sub Run_Create_Defects()
    Dim ws As Worksheet, df As Worksheet, st As Worksheet, r As Variant, k As Long, id As String, no As String, n As Long, skip As Long, i As Long, s As String, e As String, h As Variant, cD As Long, rows_ As Collection
    Set ws = Sh(SHEET_CASES)
    Set rows_ = SelRows(ws) ' before a new sheet takes over the screen
    Set df = GetSh(SHEET_DEFECTS, HEADS)
    If HasSh(SHEET_STEPS) Then Set st = Sh(SHEET_STEPS)
    cD = AddCol(ws, "Defect ID")
    For Each r In rows_
        id = Txt(ws.Cells(r, Col(ws, "Case ID")).Value)
        If Verdict(ws.Cells(r, Col(ws, "Status")).Value) <> "Fail" Or Len(Txt(ws.Cells(r, cD).Value)) > 0 Then
            skip = skip + 1
        Else
            s = ""
            e = ""
            If Not st Is Nothing Then
                For i = 2 To LastRow(st)
                    If StrComp(Txt(st.Cells(i, Col(st, "Case ID")).Value), id, vbTextCompare) = 0 Then
                        s = s & IIf(Len(s) > 0, vbLf, "") & Txt(st.Cells(i, Col(st, "Step")).Value) & ". " & Txt(st.Cells(i, Col(st, "Action")).Value)
                        If Verdict(Cel(st, i, Col(st, "Result", False))) = "Fail" Or Len(e) = 0 Then e = Txt(st.Cells(i, Col(st, "Expected")).Value)
                    End If
                Next i
            End If
            k = LastRow(df) + 1
            no = NextId(df, Col(df, "Defect ID"), "DEF-", 4)
            df.Cells(k, Col(df, "Defect ID")).Value = no
            df.Cells(k, Col(df, "Case ID")).Value = id
            df.Cells(k, Col(df, "Status")).Value = "New"
            If Col(df, "Opened", False) > 0 Then df.Cells(k, Col(df, "Opened")).Value = Date
            If Col(df, "Steps", False) > 0 Then df.Cells(k, Col(df, "Steps")).Value = s
            If Col(df, "Expected", False) > 0 Then df.Cells(k, Col(df, "Expected")).Value = e
            If Col(df, "Actual", False) > 0 Then df.Cells(k, Col(df, "Actual")).Value = Cel(ws, r, Col(ws, "Actual Result", False))
            For Each h In Array("Module", "Title", "Environment", "Evidence")
                If Col(df, h, False) > 0 Then df.Cells(k, Col(df, h)).Value = Cel(ws, r, Col(ws, h, False))
            Next h
            ws.Cells(r, cD).Value = no
            n = n + 1
        End If
    Next r
    Say n & " defect(s) created, " & skip & " row(s) skipped (not failed, or already linked)."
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

Private Function GetSh(ByVal shName As String, ByVal heads As String) As Worksheet
    ' The existing sheet, or a new one with these headers
    If HasSh(shName) Then
        Set GetSh = ActiveWorkbook.Worksheets(shName)
    Else
        Set GetSh = NewSh(shName)
        Head GetSh, heads
    End If
End Function

Private Sub Head(ByVal ws As Worksheet, ByVal heads As String, Optional ByVal r As Long = 1)
    Dim a As Variant, i As Long
    a = Split(heads, ",")
    For i = 0 To UBound(a)
        ws.Cells(r, i + 1).Value = Trim$(a(i))
    Next i
    With ws.Cells(r, 1).Resize(1, UBound(a) + 1)
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = 7884319
        .VerticalAlignment = xlCenter
    End With
End Sub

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

Private Function NextId(ByVal ws As Worksheet, ByVal c As Long, ByVal prefix As String, Optional ByVal digits As Long = 3) As String
    ' Highest number already used with this prefix, plus one
    Dim r As Long, s As String, m As Double
    For r = 2 To LastRow(ws)
        s = Txt(ws.Cells(r, c).Value)
        If StrComp(Left$(s, Len(prefix)), prefix, vbTextCompare) = 0 Then
            s = Mid$(s, Len(prefix) + 1)
            If Len(s) > 0 And Len(s) < 10 And Not s Like "*[!0-9]*" Then
                If CDbl(s) > m Then m = CDbl(s)
            End If
        End If
    Next r
    NextId = prefix & Format$(m + 1, String$(digits, "0"))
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
