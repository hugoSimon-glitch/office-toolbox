Attribute VB_Name = "mod_Quick_Chart"
' @Title: 自動為目前表格產生簡易柱狀圖表
' @Covers: vba2_xl_19
' @Summary: 一鍵建立美觀圖表並自動放去表格右側。
' @Category: closing
' @App: Excel
' @Macro: Create_Quick_Chart
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Click inside a table (first column = labels, first row = series
' names, numbers in the rest) and run. A clustered column chart is
' added to the right of the table, two columns away, sized to
' the table's height (at least 15 rows). Total rows / columns
' whose label contains "Total" are left out so they do not dwarf
' the other bars. Title = the sheet name (edit it after).
' Style: no 3-D, light gridlines, data labels off, legend at the
' bottom, thousand separators on the axis.
'==============================================================

' ---- Settings ----
Private Const CHART_WIDTH As Double = 480
Private Const SKIP_TOTALS As Boolean = True

Public Sub Create_Quick_Chart()
    Dim prevScreen As Boolean
    Dim ws As Worksheet
    Dim tbl As Range, src As Range
    Dim co As ChartObject
    Dim lastR As Long, lastC As Long
    Dim h As Double

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    Set tbl = ActiveCell.CurrentRegion
    If tbl.Rows.Count < 2 Or tbl.Columns.Count < 2 Then
        MsgBox "Click inside a table with labels in the first column and a header row.", vbExclamation, "mod_Quick_Chart"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    lastR = tbl.Rows.Count
    lastC = tbl.Columns.Count
    If SKIP_TOTALS Then
        Do While lastR > 2 And InStr(1, CStr(tbl.Cells(lastR, 1).Value), "total", vbTextCompare) > 0
            lastR = lastR - 1
        Loop
        Do While lastC > 2 And InStr(1, CStr(tbl.Cells(1, lastC).Value), "total", vbTextCompare) > 0
            lastC = lastC - 1
        Loop
    End If
    Set src = tbl.Resize(lastR, lastC)
    h = tbl.Height
    If h < ws.Rows(1).Height * 15 Then h = ws.Rows(1).Height * 15
    Set co = ws.ChartObjects.Add(Left:=tbl.Offset(0, tbl.Columns.Count + 1).Left, Top:=tbl.Top, Width:=CHART_WIDTH, Height:=h)
    With co.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=src, PlotBy:=xlColumns
        .HasTitle = True
        .ChartTitle.Text = ws.Name
        .HasLegend = (lastC > 2)
        If .HasLegend Then .Legend.Position = xlLegendPositionBottom
        .Axes(xlValue).TickLabels.NumberFormat = "#,##0"
        .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = RGB(217, 217, 217)
    End With
    co.Select
    MsgBox "Chart added. Drag it or edit the title as you need.", vbInformation, "mod_Quick_Chart"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Quick_Chart"
    Resume CleanExit
End Sub