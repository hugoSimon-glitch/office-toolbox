Attribute VB_Name = "mod_Unmerge_Fill"
' @Title: 批量取消合併儲存格並向下填滿
' @Category: closing
' @App: Excel
' @Macro: Unmerge_And_Fill / Fill_Down_Blanks
' @Summary: 將 Merged Cells 取消並補返對應值，方便做 PivotTable。
' @Covers: vba_xl_08
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Unmerge_Fill  (covers vba_xl_08)
' Get data ready for PivotTables / filters.
'   Unmerge_And_Fill  : every merged block in the selection (or in the
'                       whole used range if one cell is selected) is
'                       unmerged and every cell of the block gets the
'                       top-left value.
'   Fill_Down_Blanks  : in the selected columns, blank cells below the
'                       first row of the selection take the value above
'                       (constants written, no formulas left behind).
' Alignment "Center Across Selection" is applied to unmerged header
' blocks spanning one row, so headers still look centred.
'==============================================================

Public Sub Unmerge_And_Fill()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim rng As Range
    Dim c As Range
    Dim m As Range
    Dim v As Variant
    Dim done As Object
    Dim n As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then GoTo CleanExit
    If Selection.Cells.Count = 1 Then
        Set rng = ActiveSheet.UsedRange
    Else
        Set rng = Selection
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set done = CreateObject("Scripting.Dictionary")
    For Each c In rng.Cells
        If c.MergeCells Then
            Set m = c.MergeArea
            If Not done.Exists(m.Address) Then
                done.Add m.Address, 1
                v = m.Cells(1, 1).Value
                m.UnMerge
                m.Value = v
                If m.Rows.Count = 1 And m.Columns.Count > 1 Then
                    m.HorizontalAlignment = xlCenterAcrossSelection
                End If
                n = n + 1
            End If
        End If
    Next c

    MsgBox n & " merged block(s) unmerged and filled.", vbInformation, "mod_Unmerge_Fill"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Unmerge_Fill"
    Resume CleanExit
End Sub

Public Sub Fill_Down_Blanks()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim rng As Range
    Dim col As Range
    Dim lastRow As Long
    Dim r As Long
    Dim n As Long
    Dim firstRow As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then GoTo CleanExit
    Set rng = Selection.Areas(1)
    firstRow = rng.Row

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' stop at the last row that has data in any column of the used range
    lastRow = ActiveSheet.UsedRange.Row + ActiveSheet.UsedRange.Rows.Count - 1
    If rng.Rows.Count > 1 Then lastRow = Application.Min(lastRow, rng.Row + rng.Rows.Count - 1)

    For Each col In rng.Columns
        For r = firstRow + 1 To lastRow
            With ActiveSheet.Cells(r, col.Column)
                If IsEmpty(.Value) And Not .HasFormula Then
                    If Not IsEmpty(.Offset(-1, 0).Value) Then
                        .Value = .Offset(-1, 0).Value
                        .NumberFormat = .Offset(-1, 0).NumberFormat
                        n = n + 1
                    End If
                End If
            End With
        Next r
    Next col

    MsgBox n & " blank cell(s) filled.", vbInformation, "mod_Unmerge_Fill"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Unmerge_Fill"
    Resume CleanExit
End Sub