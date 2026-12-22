Attribute VB_Name = "mod_Print_Page_Check"
' @Title: 列印版報表頁數與截斷檢查
' @Covers: n300_vba_090
' @Summary: 列出每張工作表預計頁數、縮放比例、紙張方向同可能被截斷嘅闊欄。
' @Category: export
' @App: Excel
' @Macro: Check_Print_Pages
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Lists every visible sheet with the number of printed pages, paper,
' direction, scale, print area and which columns fall onto a second
' page across, so you can fix them before printing.
' Excel needs an installed printer (Microsoft Print to PDF is enough).
'==============================================================

Private Const MOD_NAME As String = "mod_Print_Page_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Print_Pages()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Print_Pages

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

Private Sub Run_Check_Print_Pages()
    Dim ws As Worksheet, o As Worksheet, k As Long, i As Long, cut_ As String, pg As Long, start_ As Worksheet, z As String, bad As Long, tot As Long
    Set start_ = ActiveSheet
    Set o = NewSh("Print Check")
    Head o, "Sheet,Pages,Direction,Paper,Scale,Print Area,Columns On Second Page"
    k = 1
    For Each ws In ActiveWorkbook.Worksheets
        If Not ws Is o And ws.Visible = xlSheetVisible Then
            If WorksheetFunction.CountA(ws.Cells) > 0 Then
                pg = 0
                cut_ = ""
                On Error Resume Next
                pg = ws.PageSetup.Pages.Count
                If ws.VPageBreaks.Count > 0 Then
                    i = ws.VPageBreaks(1).Location.Column
                    If Err.Number = 0 Then cut_ = "from column " & Split(ws.Cells(1, i).Address(True, False), "$")(0)
                End If
                On Error GoTo 0
                If VarType(ws.PageSetup.Zoom) = vbBoolean Then z = "Fit to " & ws.PageSetup.FitToPagesWide & " wide" Else z = ws.PageSetup.Zoom & "%"
                k = k + 1
                PutRow o, k, ws.Name, IIf(pg > 0, pg, "(no printer)"), IIf(ws.PageSetup.Orientation = xlLandscape, "Landscape", "Portrait"), IIf(ws.PageSetup.PaperSize = 9, "A4", IIf(ws.PageSetup.PaperSize = 8, "A3", IIf(ws.PageSetup.PaperSize = 1, "Letter", "No. " & ws.PageSetup.PaperSize))), z, IIf(Len(ws.PageSetup.PrintArea) > 0, ws.PageSetup.PrintArea, "(whole sheet)"), cut_
                tot = tot + pg
                If Len(cut_) > 0 Then
                    bad = bad + 1
                    o.Cells(k, 7).Interior.Color = 10284031
                End If
            End If
        End If
    Next ws
    Look o
    Say k - 1 & " sheet(s), " & tot & " page(s) in total, " & bad & " sheet(s) too wide for one page."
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
