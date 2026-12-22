Attribute VB_Name = "mod_Case_Print_Pages"
' @Title: 個案工作表轉一案一頁列印版
' @Covers: n300_vba_007
' @Summary: 將每個個案排成獨立一頁，包括步驟、結果、簽名同證據欄，方便現場手填。
' @Category: export
' @App: Excel
' @Macro: Make_Case_Pages
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Makes a new sheet with one page per case: details, steps, a result
' box for each step, evidence and signature lines. Select cases first
' to print only those; select a single cell in row 1 to print all.
' Check the result in Print Preview before printing.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_STEPS As String = "Steps"
Private Const BLANK_LINES As Long = 3 ' spare step lines on each page

Private Const MOD_NAME As String = "mod_Case_Print_Pages"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Case_Pages()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Case_Pages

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

Private Sub Run_Make_Case_Pages()
    Dim ws As Worksheet, st As Worksheet, o As Worksheet, rows_ As Collection, r As Variant, i As Long, k As Long, top As Long, n As Long, id As String, h As Variant, c As Long, cId As Long
    Set ws = Sh(SHEET_CASES)
    Set st = Sh(SHEET_STEPS)
    cId = Col(ws, "Case ID")
    If ActiveSheet Is ws And ActiveCell.Row > 1 Then
        Set rows_ = SelRows(ws)
    Else
        Set rows_ = New Collection
        For i = 2 To LastRow(ws)
            If Len(Txt(ws.Cells(i, cId).Value)) > 0 Then rows_.Add i
        Next i
    End If
    If rows_.Count = 0 Then Fail "There is no case to print."
    Set o = NewSh("Case Pages")
    o.Columns(1).ColumnWidth = 14
    o.Range("B:C").ColumnWidth = 34
    o.Columns(4).ColumnWidth = 14
    o.Range("A:D").WrapText = True
    o.Range("A:D").VerticalAlignment = xlTop
    k = 1
    For Each r In rows_
        id = Txt(ws.Cells(r, cId).Value)
        If k > 1 Then o.HPageBreaks.Add o.Cells(k, 1)
        o.Cells(k, 1).Value = id
        o.Cells(k, 1).Resize(1, 2).Font.Size = 14
        o.Cells(k, 1).Font.Bold = True
        o.Cells(k, 2).Value = Cel(ws, r, Col(ws, "Title", False))
        For Each h In Array("Module", "Req ID", "Precondition", "Tester")
            c = Col(ws, h, False)
            If c > 0 Then
                k = k + 1
                o.Cells(k, 1).Value = h
                o.Cells(k, 2).Value = ws.Cells(r, c).Value
            End If
        Next h
        k = k + 2
        top = k
        Head o, "Step,Action,Expected,Pass / Fail", k
        For i = 2 To LastRow(st)
            If StrComp(Txt(st.Cells(i, Col(st, "Case ID")).Value), id, vbTextCompare) = 0 Then
                k = k + 1
                PutRow o, k, st.Cells(i, Col(st, "Step")).Value, st.Cells(i, Col(st, "Action")).Value, st.Cells(i, Col(st, "Expected")).Value
            End If
        Next i
        k = k + BLANK_LINES
        o.Range(o.Cells(top, 1), o.Cells(k, 4)).Borders.Color = 10921638
        For Each h In Array("Actual result:", "Evidence ref.:", "Defect no.:", "Tester signature / date:", "Reviewer signature / date:")
            k = k + 2
            o.Cells(k, 1).Value = h
            o.Cells(k, 2).Resize(1, 3).Borders(xlEdgeBottom).Color = 10921638
        Next h
        k = k + 2
        n = n + 1
    Next r
    On Error Resume Next ' page setup needs a printer
    With o.PageSetup
        .Orientation = xlPortrait
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterFooter = "Page &P / &N"
    End With
    On Error GoTo 0
    Say n & " case page(s) are on sheet """ & o.Name & """."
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

Private Sub PutRow(ByVal ws As Worksheet, ByVal r As Long, ParamArray v() As Variant)
    ' Text that looks like a number, date or formula stays text
    Dim i As Long, x As Variant
    For i = 0 To UBound(v)
        x = v(i)
        If VarType(x) = vbString Then
            If Len(x) > 0 Then
                If IsNumeric(x) Or IsDate(x) Or InStr("=+-@'", Left$(x, 1)) > 0 Then x = "'" & x
            End If
        End If
        If Not IsEmpty(x) And Not IsNull(x) Then ws.Cells(r, i + 1).Value = x
    Next i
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
