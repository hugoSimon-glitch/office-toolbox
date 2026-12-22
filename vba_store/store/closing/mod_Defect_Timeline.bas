Attribute VB_Name = "mod_Defect_Timeline"
' @Title: 缺陷留言時間線檢視
' @Covers: n300_vba_057
' @Summary: 將分散更新欄按日期整成單一時間線，方便查邊個幾時改咗乜。
' @Category: closing
' @App: Excel
' @Macro: Show_Defect_Timeline
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Collects dates and dated comments of the selected defects (or of all,
' when a header cell is selected) into one list in date order. Comment
' lines that start with [yyyy-mm-dd name] are split into date, person
' and text; other lines are kept under the date above them.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"

Private Const MOD_NAME As String = "mod_Defect_Timeline"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Show_Defect_Timeline()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Defect_Timeline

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

Private Sub Run_Show_Defect_Timeline()
    Dim ws As Worksheet, o As Worksheet, r As Variant, rows_ As Collection, i As Long, k As Long, id As String, ln_ As Variant, d As Variant, who As String, s As String, h As Variant, p As Long
    Set ws = Sh(SHEET_DEFECTS)
    If ActiveSheet Is ws And ActiveCell.Row > 1 Then
        Set rows_ = SelRows(ws)
    Else
        Set rows_ = New Collection
        For i = 2 To LastRow(ws)
            rows_.Add i
        Next i
    End If
    Set o = NewSh("Defect Timeline")
    Head o, "Date,Defect ID,By,What Happened,Order"
    k = 1
    For Each r In rows_
        id = Txt(ws.Cells(r, Col(ws, "Defect ID")).Value)
        For Each h In Array("Opened", "Due", "Closed")
            If IsDate(Cel(ws, r, Col(ws, h, False))) Then
                k = k + 1
                PutRow o, k, CDate(Cel(ws, r, Col(ws, h, False))), id, IIf(h = "Opened", Txt(Cel(ws, r, Col(ws, "Reported By", False))), ""), h, IIf(h = "Opened", 0, 99999)
            End If
        Next h
        d = Empty
        For Each ln_ In Split(Txt(Cel(ws, r, Col(ws, "Comments", False))), vbLf)
            s = Trim$(ln_)
            If Len(s) > 0 Then
                who = ""
                If s Like "[[]####-##-##*]*" Then
                    p = InStr(s, "]")
                    d = DateSerial(Mid$(s, 2, 4), Mid$(s, 7, 2), Mid$(s, 10, 2))
                    who = Trim$(Mid$(s, 12, p - 12))
                    s = Trim$(Mid$(s, p + 1))
                End If
                k = k + 1
                PutRow o, k, d, id, who, s, k
            End If
        Next ln_
    Next r
    If k = 1 Then Fail "No date or comment was found."
    o.Range("A1").Resize(k, 5).Sort o.Range("A1"), xlAscending, o.Range("E1"), , xlAscending, Header:=xlYes
    o.Columns(5).Delete
    o.Columns(1).NumberFormat = "yyyy-mm-dd"
    Look o
    Say k - 1 & " event(s) for " & rows_.Count & " defect(s). Lines without a date are at the end."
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

Private Sub Look(ByVal ws As Worksheet)
    ' Column widths, wrapping and a filter on row 1
    Dim c As Long, n As Long
    n = LastCol(ws)
    ws.Range(ws.Columns(1), ws.Columns(n)).AutoFit
    For c = 1 To n
        If ws.Columns(c).ColumnWidth > 50 Then
            ws.Columns(c).ColumnWidth = 50
            ws.Columns(c).WrapText = True
        End If
    Next c
    If Not ws.AutoFilterMode And LastRow(ws) > 1 Then ws.Cells(1, 1).Resize(LastRow(ws), n).AutoFilter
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
