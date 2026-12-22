Attribute VB_Name = "mod_Legacy_Report_Parse"
' @Title: 舊系統報表文字檔貼入重整
' @Covers: n300_vba_067
' @Summary: 將固定寬度報表貼上內容拆欄、移除分頁標題同小計，轉成可核對清單。
' @Category: cleaning
' @App: Excel
' @Macro: Parse_Legacy_Report
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Paste an old system report into column A, one line per cell. Describe
' the columns on the Report Layout sheet: Field, Start, Length, Type
' (Text, Number, Date). Lines where a Number field is not a number, and
' lines with words in SKIP_WORDS (page titles, subtotals), are left out.
' Skipped lines are kept in a second list so you can check them.
'==============================================================

' ---- Settings ----
Private Const SHEET_LAYOUT As String = "Report Layout"
Private Const SKIP_WORDS As String = "Total,Subtotal,Page ,Printed,-----,====="

Private Const MOD_NAME As String = "mod_Legacy_Report_Parse"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Parse_Legacy_Report()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Parse_Legacy_Report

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

Private Sub Run_Parse_Legacy_Report()
    Dim ws As Worksheet, ly As Worksheet, o As Worksheet, sk As Worksheet, r As Long, i As Long, n As Long, m As Long, s As String, v As String, a() As Variant, ok As Boolean, w_ As Variant, why As String, neg As Boolean, f As Long
    Set ws = ActiveSheet
    Set ly = Sh(SHEET_LAYOUT)
    If ws Is ly Then Fail "Go to the sheet with the pasted report first."
    f = LastRow(ly) - 1
    If f < 1 Then Fail "The layout is empty."
    Set o = NewSh("Parsed Report")
    For i = 1 To f
        o.Cells(1, i).Value = Txt(ly.Cells(i + 1, Col(ly, "Field")).Value)
    Next i
    o.Cells(1, f + 1).Value = "Source Row"
    o.Rows(1).Font.Bold = True
    Set sk = NewSh("Skipped Lines")
    Head sk, "Source Row,Reason,Line"
    n = 1
    m = 1
    ReDim a(1 To f)
    For r = 1 To LastRow(ws)
        s = ""
        If Not IsError(ws.Cells(r, 1).Value) Then s = CStr(ws.Cells(r, 1).Value)
        If Len(Trim$(s)) > 0 Then
            why = ""
            For Each w_ In Split(SKIP_WORDS, ",")
                If Len(why) = 0 And InStr(1, s, w_, vbTextCompare) > 0 Then why = "Contains " & Trim$(w_)
            Next w_
            For i = 1 To f
                v = Trim$(Mid$(s, CLng(ly.Cells(i + 1, Col(ly, "Start")).Value), CLng(ly.Cells(i + 1, Col(ly, "Length")).Value)))
                a(i) = v
                Select Case LCase$(Txt(ly.Cells(i + 1, Col(ly, "Type")).Value))
                    Case "number"
                        neg = Right$(v, 1) = "-" Or (Left$(v, 1) = "(" And Right$(v, 1) = ")") Or UCase$(Right$(v, 2)) = "CR"
                        v = Replace(Replace(Replace(Replace(UCase$(v), ",", ""), "(", ""), ")", ""), "CR", "")
                        If Right$(v, 1) = "-" Then v = Left$(v, Len(v) - 1)
                        v = Trim$(Replace(v, "DR", ""))
                        If Len(v) > 0 And IsNumeric(v) Then
                            a(i) = CDbl(v) * IIf(neg, -1, 1)
                        ElseIf Len(why) = 0 Then
                            why = o.Cells(1, i).Value & " is not a number"
                        End If
                    Case "date"
                        If IsDate(v) Then a(i) = CDate(v)
                End Select
            Next i
            If Len(why) > 0 Then
                m = m + 1
                PutRow sk, m, r, why, s
            Else
                n = n + 1
                For i = 1 To f
                    If VarType(a(i)) = vbString Then o.Cells(n, i).NumberFormat = "@"
                    o.Cells(n, i).Value = a(i)
                Next i
                o.Cells(n, f + 1).Value = r
            End If
        End If
    Next r
    o.Columns.AutoFit
    Look sk
    Say n - 1 & " line(s) read, " & m - 1 & " line(s) skipped. Please look through Skipped Lines once."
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
