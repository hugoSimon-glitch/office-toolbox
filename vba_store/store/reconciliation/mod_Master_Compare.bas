Attribute VB_Name = "mod_Master_Compare"
' @Title: 多欄組合鍵主檔核對
' @Covers: n300_vba_062
' @Summary: 以公司、編號、幣別等多欄組成鍵值，比較舊新主檔並輸出缺失同改動。
' @Category: reconciliation
' @App: Excel
' @Macro: Compare_Masters
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Compares the Old and New master sheets using several columns together
' as the key. Lists records missing in New, extra in New, and every
' column that changed. Duplicate keys are reported, not guessed.
'==============================================================

' ---- Settings ----
Private Const SHEET_OLD As String = "Old"
Private Const SHEET_NEW As String = "New"
Private Const KEY_COLS As String = "Company,Code,Currency"
Private Const IGNORE_COLS As String = "Remarks"

Private Const MOD_NAME As String = "mod_Master_Compare"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Compare_Masters()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Compare_Masters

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

Private Sub Run_Compare_Masters()
    Dim a As Worksheet, b As Worksheet, o As Worksheet, x As Object, y As Object, k As Variant, n As Long, c As Long, j As Long, h As String, u As Variant, v As Variant, miss As Long, ext As Long, chg As Long, dup As Long
    Set a = Sh(SHEET_OLD)
    Set b = Sh(SHEET_NEW)
    Set o = NewSh("Master Differences")
    Head o, "Result,Key (" & Replace(KEY_COLS, ",", " + ") & "),Column,Old,New"
    n = 1
    Set x = Index(a, o, n, dup)
    Set y = Index(b, o, n, dup)
    For Each k In x.Keys
        If Not y.Exists(k) Then
            n = n + 1
            PutRow o, n, "Missing in New", k
            miss = miss + 1
        Else
            For c = 1 To LastCol(a)
                h = Txt(a.Cells(1, c).Value)
                j = Col(b, h, False)
                If j > 0 And InStr(1, "," & KEY_COLS & "," & IGNORE_COLS & ",", "," & h & ",", vbTextCompare) = 0 Then
                    u = a.Cells(x(k), c).Value
                    v = b.Cells(y(k), j).Value
                    If Not Same(u, v) Then
                        n = n + 1
                        PutRow o, n, "Changed", k, h, IIf(IsError(u), "#ERROR", u), IIf(IsError(v), "#ERROR", v)
                        chg = chg + 1
                    End If
                End If
            Next c
        End If
    Next k
    For Each k In y.Keys
        If Not x.Exists(k) Then
            n = n + 1
            PutRow o, n, "Extra in New", k
            ext = ext + 1
        End If
    Next k
    Look o
    Say "Missing in New: " & miss & vbCrLf & "Extra in New: " & ext & vbCrLf & "Changed values: " & chg & vbCrLf & "Duplicate keys: " & dup
End Sub

Private Function Index(ByVal ws As Worksheet, ByVal o As Worksheet, ByRef n As Long, ByRef dup As Long) As Object
    Dim r As Long, k As String, h As Variant, d As Object
    Set d = Dict()
    For r = 2 To LastRow(ws)
        k = ""
        For Each h In Split(KEY_COLS, ",")
            k = k & IIf(Len(k) > 0, " | ", "") & Txt(ws.Cells(r, Col(ws, Trim$(h))).Value)
        Next h
        If Len(Replace(Replace(k, "|", ""), " ", "")) > 0 Then
            If d.Exists(k) Then
                n = n + 1
                dup = dup + 1
                PutRow o, n, "Duplicate key in " & ws.Name, k, "", "row " & d(k), "row " & r
            Else
                d(k) = r
            End If
        End If
    Next r
    Set Index = d
End Function

Private Function Same(ByVal u As Variant, ByVal v As Variant) As Boolean
    If IsError(u) Or IsError(v) Then Exit Function
    If VarType(u) = vbDouble And VarType(v) = vbDouble Then
        Same = Abs(u - v) < 0.000001
    Else
        Same = (Txt(u) = Txt(v))
    End If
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
