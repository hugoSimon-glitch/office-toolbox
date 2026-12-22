Attribute VB_Name = "mod_Report_Format"
' @Title: 月結報表一鍵專業排版 (TB / P&L / BS)
' @Category: closing
' @Summary: 自動設定統一字體 (Calibri 10)、凍結首行、標題深藍底白字、會計數字格式 (#,##0.00)、自動欄寬同 A4 橫向列印版面。
' @Tags: Formatting, 月結, P&L, Balance Sheet, 排版, Print Setup
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub Report_Format_Standard()
    Dim ws As Worksheet
    Dim rngAll As Range, rngHeader As Range
    Dim lastRow As Long, lastCol As Long
    Dim c As Long
    Dim prevScreen As Boolean

    On Error GoTo ErrHandler
    Set ws = ActiveSheet

    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then
        MsgBox "目前工作表係空白嘅。", vbExclamation, "報表排版"
        Exit Sub
    End If

    prevScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    lastRow = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                            LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    lastCol = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                            LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column

    Set rngAll = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
    Set rngHeader = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))

    ' 1. 統一字體同對齊
    With rngAll
        .Font.Name = "Calibri"
        .Font.Size = 10
        .VerticalAlignment = xlCenter
    End With

    ' 2. 標題列樣式
    With rngHeader
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
        .RowHeight = 22
        .AutoFilter
    End With

    ' 3. 數值欄自動套用會計千分位格式
    For c = 1 To lastCol
        If lastRow >= 2 Then
            Dim sampleCell As Range
            Set sampleCell = ws.Cells(2, c)
            If IsNumeric(sampleCell.Value) And Not IsDate(sampleCell.Value) And Len(Trim$(sampleCell.Value & "")) > 0 Then
                ws.Range(ws.Cells(2, c), ws.Cells(lastRow, c)).NumberFormat = "#,##0.00;(#,##0.00);""-"""
            End If
        End If
    Next c

    ' 4. 輕量框線 & 自動欄寬
    With rngAll.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(217, 217, 217)
    End With
    rngAll.Columns.AutoFit

    ' 欄寬微調上限，避免太闊
    For c = 1 To lastCol
        If ws.Columns(c).ColumnWidth > 45 Then
            ws.Columns(c).ColumnWidth = 45
        Else
            ws.Columns(c).ColumnWidth = ws.Columns(c).ColumnWidth + 2
        End If
    Next c

    ' 5. 凍結首行
    ws.Application.ActiveWindow.SplitRow = 1
    ws.Application.ActiveWindow.FreezePanes = True

    ' 6. A4 橫向一頁闊列印設定
    With ws.PageSetup
        .Orientation = xlLandscape
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$1:$1"
        .CenterHorizontally = True
    End With

    MsgBox "報表排版完成！(" & lastRow & " 列 x " & lastCol & " 欄)", vbInformation, "報表排版"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "排版失敗 (Error " & Err.Number & "): " & Err.Description, vbCritical, "報表排版錯誤"
    Resume CleanExit
End Sub
