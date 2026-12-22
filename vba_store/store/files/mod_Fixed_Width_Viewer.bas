Attribute VB_Name = "mod_Fixed_Width_Viewer"
' @Title: 固定寬度介面檔尺規檢視
' @Covers: n300_vba_085
' @Summary: 將文字檔按欄位長度切開顯示，標示長度錯誤同唔可見字元。
' @Category: files
' @App: Excel
' @Macro: View_Fixed_Width
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Describe the file on the File Layout sheet: Field, Start, Length.
' Choose the text file: each line is cut into its fields on a new sheet
' with line length and problems (wrong length, tabs, hidden characters).
' Lines starting with other record types can be left out with ONLY_TYPE.
' Length is counted in characters; systems that count bytes will differ
' when there is Chinese text, so byte length (Big5) is shown too.
'==============================================================

' ---- Settings ----
Private Const SHEET_LAYOUT As String = "File Layout"
Private Const ONLY_TYPE As String = "" ' e.g. D to read only lines starting with D
Private Const MAX_LINES As Long = 20000

Private Const MOD_NAME As String = "mod_Fixed_Width_Viewer"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub View_Fixed_Width()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_View_Fixed_Width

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

Private Sub Run_View_Fixed_Width()
    Dim ly As Worksheet, o As Worksheet, a As Variant, i As Long, f As Long, k As Long, r As Long, need As Long, s As String, p As String, why As String, bad As Long, j As Long, w_ As Long, over As Long, tot As Long
    Set ly = Sh(SHEET_LAYOUT)
    f = LastRow(ly) - 1
    If f < 1 Then Fail "The layout is empty."
    For i = 1 To f
        need = WorksheetFunction.Max(need, Num(ly.Cells(i + 1, Col(ly, "Start")).Value) + Num(ly.Cells(i + 1, Col(ly, "Length")).Value) - 1)
        If Num(ly.Cells(i + 1, Col(ly, "Start")).Value) < 1 Or Num(ly.Cells(i + 1, Col(ly, "Length")).Value) < 1 Then Fail "Start and Length must be 1 or more (layout row " & i + 1 & ")."
    Next i
    p = PickFile("Choose the text file", "*.txt;*.dat;*.csv;*.*")
    a = Split(ReadText(p), vbLf)
    Set o = NewSh("Fixed Width View")
    Head o, "Line,Length,Bytes,Problem"
    For i = 1 To f
        o.Cells(1, i + 4).Value = Txt(ly.Cells(i + 1, Col(ly, "Field")).Value)
        o.Cells(1, i + 4).Font.Bold = True
        o.Columns(i + 4).NumberFormat = "@"
    Next i
    o.Cells.Font.Name = "Consolas"
    r = 1
    For k = 0 To UBound(a)
        s = a(k)
        If Len(s) > 0 And (Len(ONLY_TYPE) = 0 Or Left$(s, Len(ONLY_TYPE)) = ONLY_TYPE) Then
            tot = tot + 1
            If r > MAX_LINES Then
                over = over + 1
            Else
                r = r + 1
                why = ""
                If Len(s) <> need Then why = "Length should be " & need
                For j = 1 To Len(s)
                    w_ = AscW(Mid$(s, j, 1)) And &HFFFF&
                    If w_ < 32 Or w_ = 160 Or (w_ >= 8203 And w_ <= 8207) Or w_ = 65279 Then
                        why = why & IIf(Len(why) > 0, "; ", "") & IIf(w_ = 9, "Tab", "Hidden character") & " at " & j
                        Exit For
                    End If
                Next j
                PutRow o, r, k + 1, Len(s), Bytes(s), why
                For i = 1 To f
                    o.Cells(r, i + 4).Value = Mid$(s, ly.Cells(i + 1, Col(ly, "Start")).Value, ly.Cells(i + 1, Col(ly, "Length")).Value)
                Next i
                If Len(why) > 0 Then
                    o.Cells(r, 1).Resize(1, 4).Interior.Color = 13551615
                    bad = bad + 1
                End If
            End If
        End If
    Next k
    Look o
    Say tot & " line(s) read, " & bad & " with a problem." & IIf(over > 0, " " & over & " line(s) over the limit were not shown.", "")
End Sub

Private Function Bytes(ByVal s As String) As Long
    ' Two bytes for every character outside ASCII
    Dim i As Long
    For i = 1 To Len(s)
        Bytes = Bytes + IIf((AscW(Mid$(s, i, 1)) And &HFFFF&) > 127, 2, 1)
    Next i
End Function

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

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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

Private Function ReadText(ByVal p As String) As String
    ' UTF-8 first, then Big5 when the file is not UTF-8
    Dim cs As Variant
    For Each cs In Array("utf-8", "big5")
        With CreateObject("ADODB.Stream")
            .Type = 2
            .Charset = cs
            .Open
            .LoadFromFile p
            ReadText = .ReadText
            .Close
        End With
        If InStr(ReadText, ChrW(&HFFFD)) = 0 Then Exit For
    Next cs
    ReadText = Replace(Replace(ReadText, vbCrLf, vbLf), vbCr, vbLf)
End Function
