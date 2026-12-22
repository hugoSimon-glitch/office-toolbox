Attribute VB_Name = "mod_Group_Subtotals"
' @Title: 自動生成每季 / 每月分組小計 (Subtotals)
' @Category: closing
' @App: Excel
' @Macro: Add_Group_Subtotals / Remove_Subtotals
' @Summary: 按類別插入小計列並套用粗體與底線格式。
' @Covers: vba_xl_14
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Group_Subtotals  (covers vba_xl_14)
' Insert subtotal rows per category, month or quarter, then format
' them (bold, thin top border, double bottom border on grand total).
'   ActiveSheet: one header row (row 1), data from row 2, no blank rows.
'   You are asked for:
'     1. the group column letter (category, or a DATE column)
'     2. the columns to sum, e.g. D,E,F
'     3. grouping mode: 1 = by value, 2 = by month, 3 = by quarter
'   Modes 2 and 3 add a helper column "Period" (yyyy-mm / yyyy-Qn) at
'   the right and group by it.
'   Data is SORTED by the group (Excel subtotals need sorted data).
' Uses Excel's own Subtotal feature, so the outline buttons (1 2 3)
' work and Remove_Subtotals undoes it.
'==============================================================

Public Sub Add_Group_Subtotals()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim txt As String
    Dim grpCol As Long
    Dim sumCols() As Variant
    Dim parts() As String
    Dim i As Long
    Dim mode As Long
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim v As Variant
    Dim rng As Range
    Dim c As Range

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    txt = InputBox("Group by which column letter?", "mod_Group_Subtotals", "A")
    If Len(Trim$(txt)) = 0 Then GoTo CleanExit
    grpCol = ws.Range(Trim$(txt) & "1").Column

    txt = InputBox("Columns to sum (comma separated letters, e.g. D,E):", "mod_Group_Subtotals", "D")
    If Len(Trim$(txt)) = 0 Then GoTo CleanExit
    parts = Split(Replace(txt, " ", ""), ",")
    ReDim sumCols(0 To UBound(parts))
    For i = 0 To UBound(parts)
        sumCols(i) = CLng(ws.Range(parts(i) & "1").Column)
    Next i

    txt = InputBox("Group mode: 1 = by value, 2 = by month, 3 = by quarter", "mod_Group_Subtotals", "1")
    If Not IsNumeric(txt) Then GoTo CleanExit
    mode = CLng(txt)
    If mode < 1 Or mode > 3 Then GoTo CleanExit

    lastRow = ws.Cells(ws.Rows.Count, grpCol).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastRow < 3 Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    On Error Resume Next
    ws.Cells.RemoveSubtotal
    On Error GoTo ErrHandler

    If mode > 1 Then
        If CStr(ws.Cells(1, lastCol).Value) <> "Period" Then lastCol = lastCol + 1
        ws.Cells(1, lastCol).Value = "Period"
        For r = 2 To lastRow
            v = ws.Cells(r, grpCol).Value
            If IsDate(v) And Not IsError(v) Then
                If mode = 2 Then
                    ws.Cells(r, lastCol).Value = "'" & Format(CDate(v), "yyyy-mm")
                Else
                    ws.Cells(r, lastCol).Value = "'" & Year(CDate(v)) & "-Q" & ((Month(CDate(v)) - 1) \ 3 + 1)
                End If
            Else
                ws.Cells(r, lastCol).Value = "(no date)"
            End If
        Next r
        grpCol = lastCol
    End If

    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
    rng.Sort Key1:=ws.Cells(2, grpCol), Order1:=xlAscending, Header:=xlYes
    rng.Subtotal GroupBy:=grpCol, Function:=xlSum, TotalList:=sumCols, _
                 Replace:=True, PageBreaks:=False, SummaryBelowData:=True

    ' format subtotal rows
    lastRow = ws.Cells(ws.Rows.Count, grpCol).End(xlUp).Row
    For r = 2 To lastRow
        Set c = ws.Cells(r, sumCols(0))
        If c.HasFormula Then
            If InStr(1, c.Formula, "SUBTOTAL(", vbTextCompare) > 0 Then
                With ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol))
                    .Font.Bold = True
                    .Borders(xlEdgeTop).LineStyle = xlContinuous
                    .Borders(xlEdgeTop).Weight = xlThin
                    If r = lastRow Then
                        .Borders(xlEdgeBottom).LineStyle = xlDouble
                    End If
                End With
            End If
        End If
    Next r
    For i = 0 To UBound(sumCols)
        ws.Columns(sumCols(i)).NumberFormat = "#,##0.00;[Red](#,##0.00)"
    Next i
    ws.Outline.ShowLevels RowLevels:=3
    Application.Calculate

    MsgBox "Subtotals added. Use the outline buttons 1 / 2 / 3 on the left.", vbInformation, "mod_Group_Subtotals"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Group_Subtotals"
    Resume CleanExit
End Sub

Public Sub Remove_Subtotals()
    On Error GoTo ErrHandler
    ActiveSheet.Cells.RemoveSubtotal
    MsgBox "Subtotals removed. (A helper column 'Period', if any, is left in place.)", vbInformation, "mod_Group_Subtotals"
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Group_Subtotals"
End Sub