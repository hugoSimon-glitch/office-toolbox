Attribute VB_Name = "mod_Deduplicate_KeepLatest"
' @Title: 智能去重（保留最新一筆並匯出重複紀錄）
' @Category: cleaning
' @Summary: 根據指定關鍵欄（如 Invoice No.）檢查重複，保留最尾一筆並將被移除嘅重複項另存去 Duplicates_Removed 工作表方便 Audit Trail。
' @Tags: Deduplicate, 去重, Invoice, Audit Trail, Cleaning
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub Deduplicate_Keep_Latest()
    Dim ws As Worksheet, wsDup As Worksheet
    Dim wb As Workbook
    Dim colInput As String, keyCol As Long
    Dim lastRow As Long, lastCol As Long, i As Long, dupRow As Long
    Dim dict As Object, k As String
    Dim prevScreen As Boolean, prevCalc As XlCalculation

    colInput = InputBox("請輸入用作去重嘅關鍵欄位字母（例如 Invoice No. 係 B）：", "智能去重 (保留最新)", "B")
    If Len(Trim$(colInput)) = 0 Then Exit Sub

    On Error GoTo ErrHandler
    Set wb = ActiveWorkbook
    Set ws = ActiveSheet
    keyCol = ws.Columns(UCase$(Trim$(colInput))).Column
    lastRow = ws.Cells(ws.Rows.Count, keyCol).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then
        MsgBox "找不到資料列。", vbExclamation, "智能去重"
        Exit Sub
    End If

    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    ' 建立或清空 Audit Trail 工作表
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets("Duplicates_Removed").Delete
    Application.DisplayAlerts = True
    On Error GoTo ErrHandler

    Set wsDup = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsDup.Name = "Duplicates_Removed"
    ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).Copy Destination:=wsDup.Cells(1, 1)
    dupRow = 2

    ' 由最尾向上掃描：第一次見到就保留，之後再見到就搬去 Duplicates_Removed
    For i = lastRow To 2 Step -1
        k = Trim$(ws.Cells(i, keyCol).Value & "")
        If Len(k) > 0 Then
            If dict.Exists(k) Then
                ws.Range(ws.Cells(i, 1), ws.Cells(i, lastCol)).Copy Destination:=wsDup.Cells(dupRow, 1)
                dupRow = dupRow + 1
                ws.Rows(i).Delete
            Else
                dict.Add k, i
            End If
        End If
    Next i

    wsDup.Columns.AutoFit
    ws.Activate

    If dupRow = 2 Then
        Application.DisplayAlerts = False
        wsDup.Delete
        Application.DisplayAlerts = True
        MsgBox "檢查完成：沒有發現重複項目！", vbInformation, "智能去重"
    Else
        MsgBox "去重完成！已移除 " & (dupRow - 2) & " 筆重複項，並保留於工作表 'Duplicates_Removed' 作核對用途。", vbInformation, "智能去重"
    End If

CleanExit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "去重失敗 (Error " & Err.Number & "): " & Err.Description, vbCritical, "智能去重錯誤"
    Resume CleanExit
End Sub
