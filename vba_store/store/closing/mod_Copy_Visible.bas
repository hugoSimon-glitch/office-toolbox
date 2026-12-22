Attribute VB_Name = "mod_Copy_Visible"
' @Title: 條件篩選結果一鍵複製至新工作表
' @Category: closing
' @App: Excel
' @Macro: Copy_Visible_To_New_Sheet
' @Summary: 只複製可見儲存格 (Visible Cells) 並自動調整欄寬。
' @Covers: vba_xl_10
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Copy_Visible  (covers vba_xl_10)
' Copy what you see after filtering (visible cells only) to a new
' worksheet, with column widths and formats, then AutoFit.
'   - If the selection is one cell, the sheet's AutoFilter range (or the
'     current region) is copied; otherwise the selection is copied.
'   - New sheet name: "<sheet>_Filtered_<hhnnss>" (max 31 chars).
'   - Formulas are pasted as values so the copy does not change later.
'==============================================================

Public Sub Copy_Visible_To_New_Sheet()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim wsN As Worksheet
    Dim src As Range
    Dim vis As Range
    Dim nm As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then GoTo CleanExit
    Set ws = ActiveSheet
    If Selection.Cells.Count > 1 Then
        Set src = Selection
    ElseIf ws.AutoFilterMode Then
        Set src = ws.AutoFilter.Range
    Else
        Set src = ActiveCell.CurrentRegion
    End If

    On Error Resume Next
    Set vis = src.SpecialCells(xlCellTypeVisible)
    On Error GoTo ErrHandler
    If vis Is Nothing Then
        MsgBox "No visible cells to copy.", vbExclamation, "mod_Copy_Visible"
        GoTo CleanExit
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set wsN = ws.Parent.Worksheets.Add(After:=ws)
    nm = Left$(ws.Name, 15) & "_Filtered_" & Format(Now, "hhnnss")
    On Error Resume Next
    wsN.Name = Left$(nm, 31)
    On Error GoTo ErrHandler

    vis.Copy
    wsN.Range("A1").PasteSpecial xlPasteColumnWidths
    wsN.Range("A1").PasteSpecial xlPasteValuesAndNumberFormats
    wsN.Range("A1").PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    wsN.UsedRange.Columns.AutoFit
    wsN.Activate
    wsN.Range("A1").Select

    MsgBox (wsN.UsedRange.Rows.Count) & " row(s) copied to '" & wsN.Name & "'.", vbInformation, "mod_Copy_Visible"

CleanExit:
    Application.CutCopyMode = False
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Copy_Visible"
    Resume CleanExit
End Sub