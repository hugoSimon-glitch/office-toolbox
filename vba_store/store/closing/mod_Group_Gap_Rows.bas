Attribute VB_Name = "mod_Group_Gap_Rows"
' @Title: 自動在每個群組之間插入空白分隔列
' @Covers: vba2_xl_14
' @Summary: 按指定欄位數值轉變自動插空行，報表更易閱讀。
' @Category: closing
' @App: Excel
' @Macro: Insert_Blank_Rows_Between_Groups
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Click a cell in the column that defines the groups (e.g.
' Department or Account) inside a table that has a header row, and
' run. Sort the table by that column first. A blank row (or
' GAP_ROWS rows) is inserted each time the value changes. Works
' from the bottom up so row numbers stay right. Only the table's
' columns are shifted down, not whole rows, so tables placed beside
' it are not split (ENTIRE_ROWS = True to insert whole rows).
' Remove the gaps later with Home > Find & Select > Go To Special >
' Blanks, or just undo by sorting again.
'==============================================================

' ---- Settings ----
Private Const GAP_ROWS As Long = 1
Private Const ENTIRE_ROWS As Boolean = False

Public Sub Insert_Blank_Rows_Between_Groups()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim tbl As Range
    Dim keyCol As Long, firstRow As Long, lastRow As Long, r As Long, n As Long
    Dim a As String, b As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    Set tbl = ActiveCell.CurrentRegion
    If tbl.Rows.Count < 3 Then
        MsgBox "Click inside a table with a header row and at least two data rows.", vbExclamation, "mod_Group_Gap_Rows"
        GoTo CleanExit
    End If
    If Not tbl.ListObject Is Nothing Then
        MsgBox "This is an Excel Table; blank rows inside a Table are not allowed. Convert to range first.", vbExclamation, "mod_Group_Gap_Rows"
        GoTo CleanExit
    End If
    keyCol = ActiveCell.Column
    firstRow = tbl.Row + 1
    lastRow = tbl.Row + tbl.Rows.Count - 1
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    For r = lastRow To firstRow + 1 Step -1
        a = Trim$(CStr(ws.Cells(r, keyCol).Value))
        b = Trim$(CStr(ws.Cells(r - 1, keyCol).Value))
        If StrComp(a, b, vbTextCompare) <> 0 Then
            If ENTIRE_ROWS Then
                ws.Rows(r).Resize(GAP_ROWS).Insert Shift:=xlDown
            Else
                ws.Range(ws.Cells(r, tbl.Column), ws.Cells(r + GAP_ROWS - 1, tbl.Column + tbl.Columns.Count - 1)).Insert Shift:=xlDown
            End If
            n = n + 1
        End If
    Next r
    MsgBox n & " gap(s) inserted between " & (n + 1) & " group(s).", vbInformation, "mod_Group_Gap_Rows"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Group_Gap_Rows"
    Resume CleanExit
End Sub