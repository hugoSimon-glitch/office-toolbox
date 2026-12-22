Attribute VB_Name = "mod_JE_Templates"
' @Title: 分錄範本庫與每月複製
' @Covers: n300_vba_137
' @Summary: 儲存常用分錄範本，每月複製後更新日期同參考號，檢查借貸相等先完成。
' @Category: closing
' @App: Excel
' @Macro: Make_Monthly_JE / Save_As_Template
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Keep regular entries on JE Templates: Template, Account, Name, Debit,
' Credit, Description. Make_Monthly_JE copies every template to a new
' sheet with month-end date and reference; {MONTH} in the description
' becomes the month. A template that does not balance is left out.
' Save_As_Template stores the selected entry lines as a new template.
'==============================================================

' ---- Settings ----
Private Const SHEET_T As String = "JE Templates"

Private Const MOD_NAME As String = "mod_JE_Templates"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Monthly_JE()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Monthly_JE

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

Private Sub Run_Make_Monthly_JE()
    Dim t As Worksheet, o As Worksheet, s As String, d As Variant, k As Variant, bal As Object, r As Long, n As Long, no As Long, bad As String, cnt As Long, ref As String
    Set t = GetSh(SHEET_T, "Template,Account,Name,Debit,Credit,Description")
    If LastRow(t) < 2 Then Fail "Fill in the " & SHEET_T & " sheet first."
    s = Ask("Month (yyyy-mm):", Format$(Date, "yyyy-mm"))
    If Not s Like "20##-##" Then Fail "Type the month like 2026-01."
    If CLng(Right$(s, 2)) < 1 Or CLng(Right$(s, 2)) > 12 Then Fail "Type the month like 2026-01."
    If HasSh("JE " & s) Then Fail "Sheet ""JE " & s & """ already exists. Nothing was made, so entries are not repeated."
    d = DateSerial(CLng(Left$(s, 4)), CLng(Right$(s, 2)) + 1, 0)
    Set bal = Dict()
    For r = 2 To LastRow(t)
        k = Txt(t.Cells(r, 1).Value)
        If Len(k) > 0 Then bal(k) = CDec(bal(k)) + CDec(Num(t.Cells(r, 4).Value)) - CDec(Num(t.Cells(r, 5).Value))
    Next r
    Set o = NewSh("JE " & s)
    Head o, "Ref,Date,Account,Name,Debit,Credit,Description,Template"
    n = 1
    For Each k In bal.Keys
        If Round(bal(k), 2) <> 0 Then
            bad = bad & vbCrLf & "  " & k & ": difference " & Format$(bal(k), "#,##0.00")
        Else
            no = no + 1
            ref = "REC-" & Replace(s, "-", "") & "-" & Format$(no, "000")
            For r = 2 To LastRow(t)
                If StrComp(Txt(t.Cells(r, 1).Value), k, vbTextCompare) = 0 Then
                    n = n + 1
                    PutRow o, n, ref, d, t.Cells(r, 2).Value, t.Cells(r, 3).Value, t.Cells(r, 4).Value, t.Cells(r, 5).Value, Replace(Txt(t.Cells(r, 6).Value), "{MONTH}", s, , , vbTextCompare), k
                End If
            Next r
        End If
    Next k
    o.Columns(2).NumberFormat = "yyyy-mm-dd"
    o.Range("E:F").NumberFormat = "#,##0.00"
    Look o
    Say no & " entry(ies) with " & n - 1 & " line(s) made for " & s & ". Please review the amounts." & IIf(Len(bad) > 0, vbCrLf & "Left out, not balanced:" & bad, "")
End Sub

Public Sub Save_As_Template()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Save_As_Template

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

Private Sub Run_Save_As_Template()
    Dim ws As Worksheet, t As Worksheet, nm As String, rows_ As Collection, r As Variant, k As Long, b As Variant, i As Long
    Set ws = ActiveSheet
    Set rows_ = SelRows(ws)
    b = CDec(0)
    For Each r In rows_
        b = b + CDec(Num(ws.Cells(r, Col(ws, "Debit")).Value)) - CDec(Num(ws.Cells(r, Col(ws, "Credit")).Value))
    Next r
    If Round(b, 2) <> 0 Then Fail "The selected lines do not balance (" & Format$(b, "#,##0.00") & ")."
    nm = Ask("Name of the template:")
    If Len(nm) = 0 Then Fail "A name is needed."
    Set t = GetSh(SHEET_T, "Template,Account,Name,Debit,Credit,Description")
    For i = 2 To LastRow(t)
        If StrComp(Txt(t.Cells(i, 1).Value), nm, vbTextCompare) = 0 Then Fail "Template """ & nm & """ already exists."
    Next i
    k = LastRow(t)
    For Each r In rows_
        k = k + 1
        PutRow t, k, nm, ws.Cells(r, Col(ws, "Account")).Value, Cel(ws, r, Col(ws, "Name", False)), ws.Cells(r, Col(ws, "Debit")).Value, ws.Cells(r, Col(ws, "Credit")).Value, Cel(ws, r, Col(ws, "Description", False))
    Next r
    Say "Template """ & nm & """ saved with " & rows_.Count & " line(s)."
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

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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
