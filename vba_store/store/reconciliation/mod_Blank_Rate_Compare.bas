Attribute VB_Name = "mod_Blank_Rate_Compare"
' @Title: 遷移資料空值比例比較
' @Covers: n300_vba_070
' @Summary: 比較每欄遷移前後空白數量同百分比，標示空值突然增加欄位。
' @Category: reconciliation
' @App: Excel
' @Macro: Compare_Blank_Rates
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Counts blanks in every column of the Old and New sheets and compares
' the percentages. Columns whose blank rate rose by more than LIMIT
' points turn red; columns missing in New are listed too.
' Cells with only spaces count as blank.
'==============================================================

' ---- Settings ----
Private Const SHEET_OLD As String = "Old"
Private Const SHEET_NEW As String = "New"
Private Const LIMIT As Double = 1.0

Private Const MOD_NAME As String = "mod_Blank_Rate_Compare"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Compare_Blank_Rates()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Compare_Blank_Rates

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

Private Sub Run_Compare_Blank_Rates()
    Dim a As Worksheet, b As Worksheet, o As Worksheet, c As Long, j As Long, k As Long, h As String, x As Long, y As Long, na As Long, nb As Long, bad As Long
    Set a = Sh(SHEET_OLD)
    Set b = Sh(SHEET_NEW)
    na = LastRow(a) - 1
    nb = LastRow(b) - 1
    If na < 1 Or nb < 1 Then Fail "Both sheets need data."
    Set o = NewSh("Blank Rates")
    Head o, "Column,Old Blank,Old %,New Blank,New %,Change (points),Result"
    k = 1
    For c = 1 To LastCol(a)
        h = Txt(a.Cells(1, c).Value)
        If Len(h) > 0 Then
            k = k + 1
            x = Blanks(a, c)
            j = Col(b, h, False)
            If j = 0 Then
                PutRow o, k, h, x, Round(x / na * 100, 1), Empty, Empty, Empty, "Column missing in New"
                bad = bad + 1
            Else
                y = Blanks(b, j)
                PutRow o, k, h, x, Round(x / na * 100, 1), y, Round(y / nb * 100, 1), Round((y / nb - x / na) * 100, 1), IIf((y / nb - x / na) * 100 > LIMIT, "More blanks than before", "OK")
                If (y / nb - x / na) * 100 > LIMIT Then bad = bad + 1
            End If
            If o.Cells(k, 7).Value <> "OK" Then o.Cells(k, 1).Resize(1, 7).Interior.Color = 13551615
        End If
    Next c
    For c = 1 To LastCol(b)
        h = Txt(b.Cells(1, c).Value)
        If Len(h) > 0 Then
            If Col(a, h, False) = 0 Then
                k = k + 1
                PutRow o, k, h, Empty, Empty, Blanks(b, c), Round(Blanks(b, c) / nb * 100, 1), Empty, "New column"
            End If
        End If
    Next c
    Look o
    Say k - 1 & " column(s) compared, " & bad & " to check. Rows: old " & na & ", new " & nb & "."
End Sub

Private Function Blanks(ByVal ws As Worksheet, ByVal c As Long) As Long
    Dim r As Long
    For r = 2 To LastRow(ws)
        If Not IsError(ws.Cells(r, c).Value) Then
            If Len(Txt(Replace(CStr(ws.Cells(r, c).Value), ChrW(160), " "))) = 0 Then Blanks = Blanks + 1
        End If
    Next r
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
