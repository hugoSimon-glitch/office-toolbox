Attribute VB_Name = "mod_Report_Paste_Clean"
' @Title: 系統報表貼上版自動清理標題頁尾
' @Covers: n300_vba_076
' @Summary: 移除重複頁標題、列印時間同空白列，保留來源列號方便回查。
' @Category: cleaning
' @App: Excel
' @Macro: Clean_Pasted_Report
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Go to the sheet with the pasted report and type which row holds the
' column names. A clean copy is made on a new sheet: repeated headers,
' blank rows and lines containing words in SKIP_WORDS are left out, and
' each row keeps its Source Row number. The pasted sheet is not changed.
'==============================================================

' ---- Settings ----
Private Const SKIP_WORDS As String = "Page ,Printed on,Run date,Report ID,End of report"

Private Const MOD_NAME As String = "mod_Report_Paste_Clean"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Clean_Pasted_Report()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Clean_Pasted_Report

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

Private Sub Run_Clean_Pasted_Report()
    Dim ws As Worksheet, o As Worksheet, s As String, hr As Long, r As Long, c As Long, w_ As Long, n As Long, k As Long, skip As Long, same_ As Boolean, p As Variant, t As String, drop_ As Boolean
    Set ws = ActiveSheet
    s = Ask("Row number of the column names:", CStr(ActiveCell.Row))
    If Not IsNumeric(s) Then Fail "Please type a row number."
    hr = CLng(s)
    If hr < 1 Or hr >= LastRow(ws) Then Fail "There is no data below that row."
    w_ = ws.Cells(hr, ws.Columns.Count).End(xlToLeft).Column
    Set o = NewSh("Clean Report")
    n = 1
    For c = 1 To w_
        o.Cells(1, c).Value = Txt(ws.Cells(hr, c).Value)
    Next c
    o.Cells(1, w_ + 1).Value = "Source Row"
    o.Rows(1).Font.Bold = True
    For r = hr + 1 To LastRow(ws)
        t = ""
        same_ = True
        For c = 1 To w_
            t = t & " " & Txt(ws.Cells(r, c).Value)
            If Txt(ws.Cells(r, c).Value) <> Txt(ws.Cells(hr, c).Value) Then same_ = False
        Next c
        drop_ = same_ Or Len(Trim$(t)) = 0
        For Each p In Split(SKIP_WORDS, ",")
            If InStr(1, t & " ", p, vbTextCompare) > 0 Then drop_ = True
        Next p
        If drop_ Then
            If Len(Trim$(t)) > 0 Then skip = skip + 1
        Else
            n = n + 1
            For c = 1 To w_
                If VarType(ws.Cells(r, c).Value) = vbString Then o.Cells(n, c).NumberFormat = "@" Else o.Cells(n, c).NumberFormat = ws.Cells(r, c).NumberFormat
                o.Cells(n, c).Value = ws.Cells(r, c).Value
            Next c
            o.Cells(n, w_ + 1).Value = r
        End If
    Next r
    Look o
    Say n - 1 & " row(s) kept, " & skip & " title or footer line(s) removed."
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
