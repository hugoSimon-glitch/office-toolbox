Attribute VB_Name = "mod_Reset_View_A1"
' @Title: 活頁簿所有工作表一鍵設為 A1 視角存檔
' @Covers: vba2_xl_20
' @Summary: 交報表前自動將每張表捲返頂部 A1 並 100% 縮放，超專業。
' @Category: closing
' @App: Excel
' @Macro: Reset_All_Sheets_To_A1
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' For every visible worksheet in the active workbook:
'   scroll to the top-left, select A1 (or the first cell below the
'   frozen panes), zoom ZOOM_PCT, and turn off Page Break Preview
'   when NORMAL_VIEW = True. Then the FIRST visible sheet is made
'   active, so the reader opens the file at the start.
' You are asked whether to save the workbook afterwards.
'==============================================================

' ---- Settings ----
Private Const ZOOM_PCT As Long = 100
Private Const NORMAL_VIEW As Boolean = True

Public Sub Reset_All_Sheets_To_A1()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim ws As Worksheet
    Dim firstWs As Worksheet
    Dim n As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For Each ws In ActiveWorkbook.Worksheets
        If ws.Visible = xlSheetVisible Then
            If firstWs Is Nothing Then Set firstWs = ws
            ws.Activate
            With ActiveWindow
                If NORMAL_VIEW Then .View = xlNormalView
                .Zoom = ZOOM_PCT
                .ScrollRow = 1
                .ScrollColumn = 1
                If .FreezePanes Then
                    ws.Cells(.SplitRow + 1, .SplitColumn + 1).Select
                Else
                    ws.Range("A1").Select
                End If
            End With
            n = n + 1
        End If
    Next ws
    If Not firstWs Is Nothing Then firstWs.Activate
    Application.ScreenUpdating = True
    If MsgBox(n & " sheet(s) reset to A1. Save the workbook now?", vbYesNo + vbQuestion, "mod_Reset_View_A1") = vbYes Then
        ActiveWorkbook.Save
    End If

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Reset_View_A1"
    Resume CleanExit
End Sub