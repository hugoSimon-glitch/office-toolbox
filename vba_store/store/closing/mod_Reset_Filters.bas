Attribute VB_Name = "mod_Reset_Filters"
' @Title: 一鍵解除所有工作表篩選並顯示全部列
' @Covers: vba2_xl_04
' @Summary: 快速 Reset 整份活頁簿嘅 AutoFilter 同隱藏列。
' @Category: closing
' @App: Excel
' @Macro: Reset_All_Filters
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' For every worksheet in the active workbook:
'   * clears sheet AutoFilter criteria (the filter buttons stay)
'   * clears the filters of every Excel Table (ListObject)
'   * unhides all rows, and all columns when UNHIDE_COLUMNS = True
'   * expands grouped (outlined) rows and columns
' Protected sheets are skipped and listed at the end.
'==============================================================

' ---- Settings ----
Private Const UNHIDE_COLUMNS As Boolean = True
Private Const EXPAND_OUTLINE As Boolean = True

Public Sub Reset_All_Filters()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim n As Long
    Dim skipped As String
    Dim curName As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    For Each ws In ActiveWorkbook.Worksheets
        curName = ws.Name
        If ws.ProtectContents Then
            skipped = skipped & vbCrLf & "  " & ws.Name
        Else
            If ws.AutoFilterMode Then
                If ws.FilterMode Then ws.ShowAllData
            End If
            For Each lo In ws.ListObjects
                If Not lo.AutoFilter Is Nothing Then lo.AutoFilter.ShowAllData
            Next lo
            ws.Rows.Hidden = False
            If UNHIDE_COLUMNS Then ws.Columns.Hidden = False
            If EXPAND_OUTLINE Then
                On Error Resume Next
                ws.Outline.ShowLevels RowLevels:=8, ColumnLevels:=8
                On Error GoTo ErrHandler
            End If
            n = n + 1
        End If
    Next ws
    MsgBox n & " sheet(s) reset." & IIf(Len(skipped) > 0, vbCrLf & "Protected, skipped:" & skipped, ""), vbInformation, "mod_Reset_Filters"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description & " (sheet " & curName & ")", vbCritical, "mod_Reset_Filters"
    Resume CleanExit
End Sub