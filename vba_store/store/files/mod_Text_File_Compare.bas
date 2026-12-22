Attribute VB_Name = "mod_Text_File_Compare"
' @Title: 介面檔兩版逐行比較
' @Covers: n300_vba_086
' @Summary: 讀取兩份文字檔，按行號或鍵值顯示增加、刪除同改動字元位置。
' @Category: files
' @App: Excel
' @Macro: Compare_Text_Files
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Choose the old and then the new text file. Leave the key question
' blank to compare line by line, or type start and length of a key,
' for example 2,10, to match lines by that key. Added, removed and
' changed lines are listed with the first position that differs.
'==============================================================

' ---- Settings ----
Private Const MAX_LINES As Long = 20000

Private Const MOD_NAME As String = "mod_Text_File_Compare"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Compare_Text_Files()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Compare_Text_Files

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

Private Sub Run_Compare_Text_Files()
    Dim a As Variant, b As Variant, s As String, st As Long, ln_ As Long, o As Worksheet, k As Long, x As Object, y As Object, z As Variant, n(1 To 3) As Long, i As Long
    a = Split(ReadText(PickFile("Choose the OLD file", "*.*")), vbLf)
    b = Split(ReadText(PickFile("Choose the NEW file", "*.*")), vbLf)
    s = Ask("Key start,length (blank = by line number):")
    If Len(s) > 0 Then
        If Not s Like "#*,#*" Then Fail "Type two numbers such as 2,10."
        st = CLng(Split(s, ",")(0))
        ln_ = CLng(Split(s, ",")(1))
        If st < 1 Or ln_ < 1 Then Fail "Start and length must be 1 or more."
    End If
    Set x = Lines(a, st, ln_)
    Set y = Lines(b, st, ln_)
    Set o = NewSh("File Differences")
    Head o, "Change,Key / Line,Position,Old,New,Old Line,New Line"
    o.Range("D:E").Font.Name = "Consolas"
    k = 1
    For Each z In x.Keys
        If Not y.Exists(z) Then
            k = k + 1
            n(1) = n(1) + 1
            PutRow o, k, "Removed", z, Empty, x(z)(0), "", x(z)(1)
        ElseIf x(z)(0) <> y(z)(0) Then
            k = k + 1
            n(2) = n(2) + 1
            i = 1
            Do While Mid$(x(z)(0), i, 1) = Mid$(y(z)(0), i, 1)
                i = i + 1
            Loop
            PutRow o, k, "Changed", z, i, x(z)(0), y(z)(0), x(z)(1), y(z)(1)
            If i <= Len(x(z)(0)) Then o.Cells(k, 4).Characters(i).Font.Color = 255
            If i <= Len(y(z)(0)) Then o.Cells(k, 5).Characters(i).Font.Color = 255
        End If
        If k > MAX_LINES Then Exit For
    Next z
    For Each z In y.Keys
        If Not x.Exists(z) And k <= MAX_LINES Then
            k = k + 1
            n(3) = n(3) + 1
            PutRow o, k, "Added", z, Empty, "", y(z)(0), Empty, y(z)(1)
        End If
    Next z
    Look o
    Say "Removed " & n(1) & ", changed " & n(2) & ", added " & n(3) & "." & IIf(k > MAX_LINES, " The list was cut at " & MAX_LINES & " lines.", "")
End Sub

Private Function Lines(ByVal a As Variant, ByVal st As Long, ByVal ln_ As Long) As Object
    ' key -> (text, line number); a repeated key gets #2, #3...
    Dim i As Long, k As String, j As Long, d As Object
    Set d = Dict()
    d.RemoveAll
    For i = 0 To UBound(a)
        If Len(a(i)) > 0 Then
            If st = 0 Then k = CStr(i + 1) Else k = Mid$(a(i), st, ln_)
            j = 1
            Do While d.Exists(k & IIf(j > 1, " #" & j, ""))
                j = j + 1
            Loop
            d(k & IIf(j > 1, " #" & j, "")) = Array(CStr(a(i)), i + 1)
        End If
    Next i
    Set Lines = d
End Function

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
