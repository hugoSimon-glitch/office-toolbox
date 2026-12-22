Attribute VB_Name = "mod_Report_Layout_Check"
' @Title: 報表版面驗收清單
' @Covers: n300_vba_078
' @Summary: 檢查標題、日期範圍、頁碼、幣別、負數格式同列印範圍，填出通過或待修正。
' @Category: closing
' @App: Excel
' @Macro: Check_Report_Layout
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Go to a report sheet and run. A checklist is added for title, date
' range, currency, page numbers, repeated header, print area, negative
' number format, error values and columns that are too narrow. Each line
' says Pass or To fix; add your own comments beside it.
'==============================================================

' ---- Settings ----
Private Const TOP_ROWS As Long = 6 ' rows searched for title, date and currency

Private Const MOD_NAME As String = "mod_Report_Layout_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Report_Layout()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Report_Layout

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

Private Sub Run_Check_Report_Layout()
    Dim ws As Worksheet, o As Worksheet, c As Range, t As String, n As Long, foot As String, hasD As Boolean, neg As Long, negBad As Long, er As Long, nar As Long, pa As String, tr As String, bad As Long
    Set ws = ActiveSheet
    For Each c In Intersect(ws.UsedRange, ws.Rows("1:" & TOP_ROWS)).Cells
        If Not IsError(c.Value) Then t = t & " " & c.Text
        If VarType(c.Value) = vbDate Then hasD = True
    Next c
    For Each c In ws.UsedRange.Cells
        If IsError(c.Value) Then
            er = er + 1
        ElseIf VarType(c.Value) = vbDouble Or VarType(c.Value) = vbCurrency Then
            If c.Value < 0 Then
                neg = neg + 1
                If InStr(c.Text, "(") = 0 And InStr(c.NumberFormat, "[Red]") = 0 Then negBad = negBad + 1
            End If
            If Left$(c.Text, 2) = "##" Then nar = nar + 1
        End If
    Next c
    On Error Resume Next ' page setup may need a printer
    foot = ws.PageSetup.CenterFooter & ws.PageSetup.LeftFooter & ws.PageSetup.RightFooter & ws.PageSetup.CenterHeader & ws.PageSetup.RightHeader & ws.PageSetup.LeftHeader
    pa = ws.PageSetup.PrintArea
    tr = ws.PageSetup.PrintTitleRows
    On Error GoTo 0
    Set o = NewSh("Layout Check")
    Head o, "Sheet,Check,Result,Detail,Comment"
    n = 1
    Add_ o, n, bad, ws.Name, "Title in the first rows", Len(Trim$(t)) > 0, Left$(Trim$(t), 100)
    Add_ o, n, bad, ws.Name, "Date or period in the first rows", hasD Or t Like "*20##*", ""
    Add_ o, n, bad, ws.Name, "Currency is stated", UCase$(t) Like "*HK[$D]*" Or UCase$(t) Like "*USD*" Or UCase$(t) Like "*CNY*" Or UCase$(t) Like "*RMB*" Or UCase$(t) Like "*EUR*" Or UCase$(t) Like "*GBP*", ""
    Add_ o, n, bad, ws.Name, "Page number in header or footer", InStr(foot, "&P") > 0, foot
    Add_ o, n, bad, ws.Name, "Header row repeats on each page", Len(tr) > 0, tr
    Add_ o, n, bad, ws.Name, "Print area is set", Len(pa) > 0, pa
    Add_ o, n, bad, ws.Name, "Negative numbers in brackets or red", negBad = 0, neg & " negative, " & negBad & " without brackets or red"
    Add_ o, n, bad, ws.Name, "No Excel error values", er = 0, er & " found"
    Add_ o, n, bad, ws.Name, "No ##### (column too narrow)", nar = 0, nar & " found"
    Look o
    Say n - 1 & " checks, " & bad & " to fix."
End Sub

Private Sub Add_(ByVal o As Worksheet, ByRef n As Long, ByRef bad As Long, ByVal nm As String, ByVal what As String, ByVal ok As Boolean, ByVal info As String)
    n = n + 1
    PutRow o, n, nm, what, IIf(ok, "Pass", "To fix"), info
    o.Cells(n, 3).Interior.Color = IIf(ok, 13561798, 13551615)
    If Not ok Then bad = bad + 1
End Sub

' ---- Shared helpers ----

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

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
